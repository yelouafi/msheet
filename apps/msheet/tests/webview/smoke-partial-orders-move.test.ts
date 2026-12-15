import {expect, test} from 'bun:test';
import {mkdir, readdir, rm} from 'node:fs/promises';
import {resolve} from 'node:path';
import {loadWorkbookRuntime} from '@msheet/workbook-runtime';
import {FORMULA_FUNCTION_PACKS} from '@msheet/formula-packs-full-preset';
import {startCompiledWorkbookServer} from './compiled-workbook-server';
import {nativeWorkbookBrowser} from './native-browser';

test('compiled original Orders partial cut: history, native/XLSX reopen and continued editing', async () => {
  const output = resolve(import.meta.dir, '../../../../.tmp/partial-move/browser');
  const downloads = resolve(output, 'downloads');
  await mkdir(output, {recursive: true}); await rm(downloads, {recursive: true, force: true}); await mkdir(downloads);
  // Preserve every pasteboard flavor, and restore only if its change count is
  // still the one produced by our native cut. Never overwrite a newer user copy.
  const helperSource = (await Bun.file(resolve(import.meta.dir, 'fixtures/system-clipboard.swift')).text())
    .replace('let belongsToTest = board.string(forType: .string)?.hasPrefix(marker) == true', 'let belongsToTest = board.changeCount == saved.changeCount')
    .replace('if operation == "save" {', `if operation == "claim" {
      var saved = try PropertyListDecoder().decode(SavedClipboard.self, from: Data(contentsOf: location))
      saved.changeCount = board.changeCount
      try PropertyListEncoder().encode(saved).write(to: location, options: .atomic)
      exit(0)
    }
    if operation == "save" {`);
  await Bun.write(resolve(output, 'clipboard.swift'), helperSource);
  const compile = Bun.spawn(['swiftc', resolve(output, 'clipboard.swift'), '-o', resolve(output, 'clipboard-helper')], {stdout: 'ignore', stderr: 'pipe'});
  expect(await compile.exited).toBe(0);
  const clipboard = async (operation: string) => {
    const process = Bun.spawn([resolve(output, 'clipboard-helper'), operation, resolve(output, 'original.plist'), 'partial-orders'], {stdout: 'ignore', stderr: 'pipe'});
    expect(await process.exited).toBe(0);
  };
  await clipboard('save');
  const server = await startCompiledWorkbookServer();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: 'ephemeral', backend: {type: 'chrome', url: false}});
  try {
    const ui = await nativeWorkbookBrowser(view, server.origin);
    await view.cdp('Browser.setDownloadBehavior', {behavior: 'allow', downloadPath: downloads});
    const open = async (path: string) => {
      const previous = await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`);
      const {root} = await view.cdp('DOM.getDocument');
      const {nodeId} = await view.cdp('DOM.querySelector', {nodeId: root.nodeId, selector: '[data-testid="workbook-open-file"]'});
      await view.cdp('DOM.setFileInputFiles', {nodeId, files: [path]});
      await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId !== ${JSON.stringify(previous)}`);
      await ui.saved();
      const doc = await ui.document(), id = doc.sheetOrder.find(id => doc.sheets[id].name === 'Orders')!;
      await view.click(`[role="tab"][data-sheet-id="${id}"]`); await ui.goTo('H4');
    };
    const command = async (id: string, query: string) => {
      await view.click('[data-testid="workbook-command-toolbar"] button[aria-label^="Search commands"]');
      await view.click('[data-testid="command-finder-input"]'); await view.type(query);
      await ui.wait(`!!document.querySelector('[role="option"][data-command-id="${id}"]:not(:disabled)')`);
      await view.evaluate(`document.querySelector('[role="option"][data-command-id="${id}"]').scrollIntoView({block: 'nearest'})`);
      await view.click(`[role="option"][data-command-id="${id}"]`);
      await ui.wait(`!document.querySelector('[data-testid="command-finder-layer"]')`);
    };
    const chord = async (key: string, command: string) => {
      await view.cdp('Input.dispatchKeyEvent', {type: 'keyDown', key, code: `Key${key.toUpperCase()}`, modifiers: 4, windowsVirtualKeyCode: key.toUpperCase().charCodeAt(0), commands: [command]});
      await view.cdp('Input.dispatchKeyEvent', {type: 'keyUp', key, code: `Key${key.toUpperCase()}`, modifiers: 4, windowsVirtualKeyCode: key.toUpperCase().charCodeAt(0)});
    };
    const check = async (edited = false) => {
      const doc = await ui.document(), id = doc.sheetOrder.find(id => doc.sheets[id].name === 'Orders')!;
      const loaded = loadWorkbookRuntime(doc, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
      expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
      try {
        const snapshot = loaded.runtime.snapshot();
        expect([5, 6, 7].map(col => snapshot.cell(id, {row: 1, col})?.input ?? '')).toEqual(['', '', '']);
        expect([5, 6, 7].map(col => snapshot.cell(id, {row: 3, col})?.input)).toEqual(['=LET(g,C2*D2,g*(1-E2))', '=F4*Rates!$B$2', '=F4+G4']);
        expect(snapshot.cell(id, {row: 3, col: 7})?.value).toEqual({kind: 'number', value: edited ? 20.4 : 10.2});
        expect(snapshot.cell(id, {row: 1, col: 11})?.input).toBe('=SUM(H3:H62)');
        const total = snapshot.cell(id, {row: 1, col: 11})?.value;
        expect(total).toMatchObject({kind: 'number'});
        if (typeof total !== 'object' || total === null || total.kind !== 'number') throw Error('Expected numeric Orders total');
        expect(total.value).toBeCloseTo(edited ? 3825.09 : 3814.89, 8);
        const filters = Object.values(doc.sheets[id].filters ?? {});
        expect(filters).toHaveLength(1);
        expect(filters[0].range).toEqual({start: {row: 0, col: 0}, end: {row: 60, col: 9}});
      } finally {loaded.runtime.dispose();}
      return doc;
    };
    await open(resolve(import.meta.dir, '../../../../docs/fixtures/practical-workflows/operations.xlsx'));
    const before = await ui.document();
    await ui.goTo('F2:H2'); await chord('x', 'Cut'); await clipboard('claim');
    await ui.goTo('F4'); await chord('v', 'Paste'); await ui.value('=LET(g,C2*D2,g*(1-E2))'); await ui.saved();
    const moved = await check(); await Bun.write(resolve(output, 'moved.png'), await view.screenshot({format: 'png'}));
    await view.press('z', {modifiers: ['Meta']}); await ui.saved(); expect(await ui.document()).toEqual(before);
    await view.press('z', {modifiers: ['Meta', 'Shift']}); await ui.saved(); expect(await ui.document()).toEqual(moved);
    for (const [extension, id, query] of [['msheet', 'file-save-copy', 'save copy'], ['xlsx', 'file-download-xlsx', 'download xlsx']] as const) {
      // Export both formats from the same committed move before editing either.
      await command(id, query);
      const deadline = Date.now() + 8000;
      let files: string[] = [];
      do {files = (await readdir(downloads)).filter(name => name.endsWith('.' + extension)); if (files.length) break; await Bun.sleep(50);} while (Date.now() < deadline);
      expect(files).toHaveLength(1);
    }
    for (const extension of ['msheet', 'xlsx']) {
      const file = (await readdir(downloads)).find(name => name.endsWith('.' + extension))!;
      await open(resolve(downloads, file)); const reopened = await check();
      if (extension === 'msheet') expect(reopened).toEqual(moved);
      await ui.goTo('C2'); await view.click(ui.formula); await chord('a', 'SelectAll'); await view.type('2'); await view.press('Enter'); await ui.saved();
      await check(true); await ui.goTo('H4'); await Bun.write(resolve(output, `reopened-${extension}.png`), await view.screenshot({format: 'png'}));
    }
  } catch (error) {
    await Bun.write(resolve(output, 'failure.png'), await view.screenshot({format: 'png'})); throw error;
  } finally {server.server.stop(true); await clipboard('restore'); await rm(resolve(output, 'original.plist'), {force: true});}
}, 90000);
