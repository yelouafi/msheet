import {expect, test} from 'bun:test';
import {mkdir, readdir, rm} from 'node:fs/promises';
import {resolve} from 'node:path';
import {loadWorkbookRuntime} from '@msheet/workbook-runtime';
import {FORMULA_FUNCTION_PACKS} from '@msheet/formula-packs-full-preset';
import {startCompiledWorkbookServer} from './compiled-workbook-server';
import {nativeWorkbookBrowser} from './native-browser';

test('compiled live spill references: author, resize, obstruct, history, native/XLSX reopen and edit', async () => {
  const output = resolve(import.meta.dir, '../../../../.tmp/spill-reference/browser'), downloads = resolve(output, 'downloads');
  await mkdir(output, {recursive: true}); await rm(downloads, {recursive: true, force: true}); await mkdir(downloads);
  const server = await startCompiledWorkbookServer();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: 'ephemeral', backend: {type: 'chrome', url: false}});
  try {
    const ui = await nativeWorkbookBrowser(view, server.origin);
    await view.cdp('Browser.setDownloadBehavior', {behavior: 'allow', downloadPath: downloads});
    const selectAll = async () => {
      await view.cdp('Input.dispatchKeyEvent', {type: 'keyDown', key: 'a', code: 'KeyA', modifiers: 4, windowsVirtualKeyCode: 65, commands: ['SelectAll']});
      await view.cdp('Input.dispatchKeyEvent', {type: 'keyUp', key: 'a', code: 'KeyA', modifiers: 4, windowsVirtualKeyCode: 65});
    };
    const edit = async (cell: string, input: string) => {
      await ui.goTo(cell); await view.click(ui.formula); await selectAll();
      if (input) await view.type(input); else await view.press('Backspace');
      await view.press('Enter'); await ui.saved();
    };
    const check = async (size: number, blocked = false) => {
      const doc = await ui.document(), sheetId = doc.sheetOrder[0];
      const loaded = loadWorkbookRuntime(doc, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
      expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
      try {
        const snapshot = loaded.runtime.snapshot(), totals: Record<number, number> = {1: 1, 2: 3, 3: 6, 4: 10}, number = (value: number) => ({kind: 'number', value});
        expect(snapshot.cell(sheetId, {row: 0, col: 0})?.value).toEqual(blocked ? {kind: 'error', type: '#SPILL!'} : number(1));
        expect(snapshot.cell(sheetId, {row: 0, col: 3})?.value).toEqual(blocked ? {kind: 'error', type: '#SPILL!'} : number(totals[size]));
        expect(snapshot.cell(sheetId, {row: 0, col: 4})?.value).toEqual(number(blocked ? 1 : size));
        expect(snapshot.cell(sheetId, {row: 0, col: 9})?.value).toEqual(blocked ? {kind: 'error', type: '#SPILL!'} : number(10 * totals[size]));
        if (!blocked) for (const col of [13, 14, 15]) expect(snapshot.cell(sheetId, {row: 0, col})?.value).toEqual(number(totals[size]));
        expect(snapshot.cell(sheetId, {row: 0, col: 18})?.value).toEqual({kind: 'error', type: '#N/A'});
        if (!blocked) expect(snapshot.cell(sheetId, {row: size - 1, col: 6})?.value).toEqual(number(size * 10));
        if (size < 3 && !blocked) expect(snapshot.cell(sheetId, {row: 2, col: 6})?.value ?? null).toBeNull();
      } finally {loaded.runtime.dispose();}
      return doc;
    };
    for (const [cell, input] of [['C1', '2'], ['A1', '=SEQUENCE(C1)'], ['D1', '=SUM(A1#)'], ['E1', '=ROWS(A1#)'],
      ['G1', '=FILTER(A1#,A1#>0)*10'], ['J1', '=SUM(G1#)'], ['L1', '=LET(x,A1#,SUM(x))'], ['A8', '=SEQUENCE(2,1,7)'], ['N1', '=SUM(IF(TRUE,A1,A8)#)'],
      ['O1', '=SUM(LET(x,IF(TRUE,A1,A8),x)#)'], ['P1', '=SUM(LAMBDA(x,x)(A1)#)'], ['Q1', '=SUM(A1#:A8#)'],
      ['R1', '=SUM(A1:A2:A8#)'], ['S1', '=IFERROR(1/0,#n/a)']]) await edit(cell, input);
    await check(2); await edit('C1', '3'); await check(3); await edit('C1', '1'); await check(1);
    await edit('A3', 'blocked'); await edit('C1', '3'); const blocked = await check(3, true);
    await ui.goTo('D1'); await Bun.write(resolve(output, 'blocked.png'), await view.screenshot({format: 'png'}));
    await edit('A3', ''); const restored = await check(3);
    await view.press('z', {modifiers: ['Meta']}); await ui.saved(); expect(await ui.document()).toEqual(blocked);
    await view.press('z', {modifiers: ['Meta', 'Shift']}); await ui.saved(); expect(await ui.document()).toEqual(restored);
    await ui.goTo('D1'); await Bun.write(resolve(output, 'live.png'), await view.screenshot({format: 'png'}));
    const command = async (id: string, query: string) => {
      await view.click('[data-testid="workbook-command-toolbar"] button[aria-label^="Search commands"]');
      await view.click('[data-testid="command-finder-input"]'); await view.type(query);
      await ui.wait(`!!document.querySelector('[role="option"][data-command-id="${id}"]:not(:disabled)')`);
      await view.evaluate(`document.querySelector('[role="option"][data-command-id="${id}"]').scrollIntoView({block: 'nearest'})`);
      await view.click(`[role="option"][data-command-id="${id}"]`);
      await ui.wait(`!document.querySelector('[data-testid="command-finder-layer"]')`);
    };
    for (const [extension, id, query] of [['msheet', 'file-save-copy', 'save copy'], ['xlsx', 'file-download-xlsx', 'download xlsx']]) {
      await command(id, query);
      const deadline = Date.now() + 8000; let files: string[] = [];
      do {files = (await readdir(downloads)).filter(name => name.endsWith('.' + extension)); if (files.length) break; await Bun.sleep(50);} while (Date.now() < deadline);
      expect(files).toHaveLength(1);
    }
    for (const extension of ['msheet', 'xlsx']) {
      const file = (await readdir(downloads)).find(name => name.endsWith('.' + extension))!;
      const previous = await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`);
      const {root} = await view.cdp('DOM.getDocument');
      const {nodeId} = await view.cdp('DOM.querySelector', {nodeId: root.nodeId, selector: '[data-testid="workbook-open-file"]'});
      await view.cdp('DOM.setFileInputFiles', {nodeId, files: [resolve(downloads, file)]});
      await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId !== ${JSON.stringify(previous)}`);
      await ui.saved(); const reopened = await check(3);
      if (extension === 'msheet') expect(reopened).toEqual(restored);
      await edit('C1', '4'); await check(4);
      await ui.goTo('D1'); await Bun.write(resolve(output, `reopened-${extension}.png`), await view.screenshot({format: 'png'}));
    }
  } catch (error) {await Bun.write(resolve(output, 'failure.png'), await view.screenshot({format: 'png'})); throw error;}
  finally {server.server.stop(true);}
}, 90000);
