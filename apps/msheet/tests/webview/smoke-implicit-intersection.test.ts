import {expect, test} from 'bun:test';
import {mkdir, readdir, rm} from 'node:fs/promises';
import {resolve} from 'node:path';
import {loadWorkbookRuntime} from '@msheet/workbook-runtime';
import {FORMULA_FUNCTION_PACKS} from '@msheet/formula-packs-full-preset';
import {startCompiledWorkbookServer} from './compiled-workbook-server';
import {nativeWorkbookBrowser} from './native-browser';

test('compiled implicit intersection: reference/array selection, resize, obstruct, history and file reopen', async () => {
  const output = resolve(import.meta.dir, '../../../../.tmp/implicit-intersection/browser'), downloads = resolve(output, 'downloads');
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
        const snapshot = loaded.runtime.snapshot(), number = (value: number) => ({kind: 'number', value});
        const error = (type: string) => ({kind: 'error', type});
        const cell = (row: number, col: number) => snapshot.cell(sheetId, {row, col})?.value ?? null;
        expect(cell(0, 0)).toEqual(blocked ? error('#SPILL!') : number(10));
        expect(cell(1, 3)).toEqual(blocked ? error('#SPILL!') : number(size === 1 ? 10 : 11));
        expect(cell(2, 3)).toEqual(blocked ? error('#SPILL!') : size === 2 ? error('#VALUE!') : number(size === 1 ? 10 : 12));
        expect(cell(1, 4)).toEqual(number(10));
        expect(cell(1, 5)).toEqual(blocked ? error('#SPILL!') : number(10));
        expect(cell(1, 6)).toEqual(blocked ? error('#SPILL!') : number(size === 1 ? 10 : 11));
        expect(cell(1, 7)).toEqual(blocked ? error('#SPILL!') : number(size === 1 ? 10 : 11));
        expect(cell(1, 8)).toEqual(number(blocked || size === 1 ? 1 : 2));
        expect(cell(1, 9)).toBe(true);
        expect(cell(1, 10)).toEqual(blocked ? error('#SPILL!') : number(size === 1 ? 10 : 11));
        expect(cell(1, 11)).toEqual(number(22));
        expect(cell(1, 12)).toEqual(number(11));
        expect(cell(1, 13)).toEqual(number(0));
        expect(cell(1, 14)).toBe(true);
        expect(cell(1, 15)).toEqual(error('#VALUE!'));
        expect(cell(2, 4)).toBeNull();
        expect(cell(1, 16)).toEqual(number(55));
      } finally {loaded.runtime.dispose();}
      return doc;
    };
    for (const [cell, input] of [['C1', '2'], ['A1', '=SEQUENCE(C1,1,10)'], ['D2', '=@A1#'], ['D3', '=@A1#'],
      ['E2', '=@SEQUENCE(C1,1,10)'], ['F2', '=@FILTER(A1#,A1#>0)'], ['G2', '=@IF(TRUE,A1#,0)'],
      ['H2', '=LET(x,A1#,@x)'], ['I2', '=ROW(@A1#)'], ['J2', '=ISREF(@A1#)'], ['K2', '=@LAMBDA(x,x)(A1#)'],
      ['B1', '11'], ['B2', '22'], ['B3', '33'], ['B6', '11'], ['B7', '22'], ['B8', '33'], ['L2', '=@B1:B3'], ['M2', '=@(B6:B8+0)'],
      ['N2', '=@Q1'], ['O2', '=ISBLANK(@Q1)'], ['P2', '=@(B6,B8)'], ['Q2', '=SUM((@B1:B3):B3)']]) await edit(cell, input);
    await check(2); await edit('C1', '3'); await check(3); await edit('C1', '1'); await check(1);
    await edit('A3', 'blocked'); await edit('C1', '3'); const blocked = await check(3, true);
    await ui.goTo('D2'); await Bun.write(resolve(output, 'blocked.png'), await view.screenshot({format: 'png'}));
    await edit('A3', ''); const restored = await check(3);
    await view.press('z', {modifiers: ['Meta']}); await ui.saved(); expect(await ui.document()).toEqual(blocked);
    await view.press('z', {modifiers: ['Meta', 'Shift']}); await ui.saved(); expect(await ui.document()).toEqual(restored);
    await ui.goTo('D2'); await Bun.write(resolve(output, 'live.png'), await view.screenshot({format: 'png'}));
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
      await ui.goTo('D2'); await Bun.write(resolve(output, `reopened-${extension}.png`), await view.screenshot({format: 'png'}));
    }
  } catch (error) {await Bun.write(resolve(output, 'failure.png'), await view.screenshot({format: 'png'})); throw error;}
  finally {server.server.stop(true);}
}, 90000);
