import {expect, test} from 'bun:test';
import {mkdir, readdir, rm} from 'node:fs/promises';
import {resolve} from 'node:path';
import {loadWorkbookRuntime} from '@msheet/workbook-runtime';
import {FORMULA_FUNCTION_PACKS} from '@msheet/formula-packs-full-preset';
import {startCompiledWorkbookServer} from './compiled-workbook-server';
import {nativeWorkbookBrowser} from './native-browser';

test('compiled selected reads: Source/Report feedback, real cycles, spills, history and file reopening', async () => {
  const output = resolve(import.meta.dir, '../../../../.tmp/selected-reference-read/browser'), downloads = resolve(output, 'downloads');
  await mkdir(output, {recursive: true}); await rm(downloads, {recursive: true, force: true}); await mkdir(downloads);
  const server = await startCompiledWorkbookServer();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: 'ephemeral', backend: {type: 'chrome', url: false}});
  try {
    const ui = await nativeWorkbookBrowser(view, server.origin);
    await view.cdp('Browser.setDownloadBehavior', {behavior: 'allow', downloadPath: downloads});
    const all = async () => {
      await view.cdp('Input.dispatchKeyEvent', {type: 'keyDown', key: 'a', code: 'KeyA', modifiers: 4, windowsVirtualKeyCode: 65, commands: ['SelectAll']});
      await view.cdp('Input.dispatchKeyEvent', {type: 'keyUp', key: 'a', code: 'KeyA', modifiers: 4, windowsVirtualKeyCode: 65});
    };
    const edit = async (cell: string, input: string) => {
      await ui.goTo(cell); await view.click(ui.formula); await all();
      if (input) await view.type(input); else await view.press('Backspace');
      await view.press('Enter'); await ui.saved();
    };
    const sheet = async (name: string) => {
      await view.click(`[data-testid="workbook-sheet-tabs"] [role="tab"][data-sheet-id="${name === 'Source' ? 'sheet-1' : 'sheet-2'}"]`);
      await ui.wait(`document.querySelector('[role="tab"][aria-selected="true"]')?.textContent.trim()`, name);
    };
    const rename = async (name: string) => {
      await view.click('[data-testid="workbook-sheet-tabs"] [role="tab"][aria-selected="true"]', {clickCount: 2});
      await ui.wait(`!!document.querySelector('input[aria-label="Rename sheet"]')`);
      await view.click('input[aria-label="Rename sheet"]'); await all(); await view.type(name); await view.press('Enter'); await ui.saved();
    };
    const check = async (value: number, spill: number | string = 11, cycle = false) => {
      const doc = await ui.document(), loaded = loadWorkbookRuntime(doc, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
      expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
      try {
        const snapshot = loaded.runtime.snapshot(), n = (value: number) => ({kind: 'number', value});
        expect(snapshot.cell('sheet-1', {row: 1, col: 0})?.value).toEqual(n(value));
        expect([3, 4, 5, 6].map(col => snapshot.cell('sheet-2', {row: 0, col})?.value)).toEqual(Array(4).fill(n(value)));
        expect(snapshot.cell('sheet-2', {row: 0, col: 7})?.value).toEqual(cycle ? {kind: 'error', type: '#CYCLE!'} : n(7));
        expect(snapshot.cell('sheet-2', {row: 1, col: 3})?.value).toEqual(typeof spill === 'string' ? {kind: 'error', type: spill} : n(spill));
        expect(snapshot.cell('sheet-2', {row: 1, col: 4})?.value).toEqual(n(10));
      } finally {loaded.runtime.dispose();}
      return doc;
    };
    await rename('Source');
    for (const [cell, input] of [['A1', '10'], ['A3', '30'], ['B1', '10'], ['B2', '20'], ['B3', '30'], ['C1', '3'], ['J1', '=SEQUENCE(C1,1,10)']]) await edit(cell, input);
    await view.click('button[aria-label="Add sheet"]'); await ui.saved(); await rename('Report');
    for (const [cell, input] of [['D1', '=@Source!A1:A3'], ['E1', '=@IF(TRUE,Source!A1:A3,0)'],
      ['F1', '=LET(x,Source!A1:A3,@x)'], ['G1', '=LAMBDA(x,@x)(Source!A1:A3)'],
      ['H1', '7'], ['D2', '=@Source!J1#'], ['E2', '=@(Source!B1:B3+0)']]) await edit(cell, input);
    await sheet('Source'); await edit('A2', '=Report!D1'); await sheet('Report'); await check(10);
    await edit('H1', '=@H1'); await check(10, 11, true); await edit('H1', '7');
    await sheet('Source'); await edit('A1', '40'); await sheet('Report');
    const changed = await check(40);
    await ui.goTo('D1'); await Bun.write(resolve(output, 'selected.png'), await view.screenshot({format: 'png'}));
    await sheet('Source'); await edit('C1', '1'); await sheet('Report'); await check(40, 10);
    await sheet('Source'); await edit('J3', 'blocked'); await edit('C1', '3'); await sheet('Report'); await check(40, '#SPILL!');
    await Bun.write(resolve(output, 'blocked.png'), await view.screenshot({format: 'png'}));
    await sheet('Source'); await edit('J3', ''); const recovered = await ui.document();
    await view.press('z', {modifiers: ['Meta']}); await ui.saved(); await sheet('Report'); await check(40, '#SPILL!');
    await ui.goTo('D1'); await view.press('z', {modifiers: ['Meta', 'Shift']}); await ui.saved(); expect(await ui.document()).toEqual(recovered); await check(40);
    const command = async (id: string, query: string) => {
      await view.click('[data-testid="workbook-command-toolbar"] button[aria-label^="Search commands"]');
      await view.click('[data-testid="command-finder-input"]'); await view.type(query);
      await ui.wait(`!!document.querySelector('[role="option"][data-command-id="${id}"]:not(:disabled)')`);
      await view.evaluate(`document.querySelector('[role="option"][data-command-id="${id}"]').scrollIntoView({block:'nearest'})`);
      await view.click(`[role="option"][data-command-id="${id}"]`);
    };
    for (const [extension, id, query] of [['msheet', 'file-save-copy', 'save copy'], ['xlsx', 'file-download-xlsx', 'download xlsx']]) {
      await command(id, query);
      const end = Date.now() + 8000; let files: string[] = [];
      do {files = (await readdir(downloads)).filter(file => file.endsWith('.' + extension)); if (files.length) break; await Bun.sleep(50);} while (Date.now() < end);
      expect(files).toHaveLength(1);
    }
    for (const extension of ['msheet', 'xlsx']) {
      const file = (await readdir(downloads)).find(file => file.endsWith('.' + extension))!;
      const previous = await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`);
      const {root} = await view.cdp('DOM.getDocument');
      const {nodeId} = await view.cdp('DOM.querySelector', {nodeId: root.nodeId, selector: '[data-testid="workbook-open-file"]'});
      await view.cdp('DOM.setFileInputFiles', {nodeId, files: [resolve(downloads, file)]});
      await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId !== ${JSON.stringify(previous)}`);
      await ui.saved(); await check(40); await sheet('Source'); await edit('A1', '50'); await sheet('Report');
      await check(50);
      await ui.goTo('D1'); await Bun.write(resolve(output, `reopened-${extension}.png`), await view.screenshot({format: 'png'}));
    }
    expect(changed.sheetOrder).toEqual(['sheet-1', 'sheet-2']);
  } finally {server.server.stop(true);}
}, 90000);
