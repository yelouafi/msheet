import {expect, test} from 'bun:test';
import {mkdir, readdir, rm} from 'node:fs/promises';
import {resolve} from 'node:path';
import {loadWorkbookRuntime} from '@msheet/workbook-runtime';
import {FORMULA_FUNCTION_PACKS} from '@msheet/formula-packs-full-preset';
import exchange from '../../../../packages/workbook-xlsx/src/__tests__/fixtures/explicit-at-excel-exchange.json';
import {startCompiledWorkbookServer} from './compiled-workbook-server';
import {nativeWorkbookBrowser} from './native-browser';

test('compiled Excel-edited import: meaning, continued editing, spills, native and XLSX exchange', async () => {
  const phase = process.env.MSHEET_EXCEL_EXCHANGE_PHASE ?? 'initial';
  const output = resolve(import.meta.dir, '../../../../.tmp/excel-legacy-import/browser', phase), downloads = resolve(output, 'downloads');
  await mkdir(output, {recursive: true}); await rm(downloads, {recursive: true, force: true}); await mkdir(downloads);
  const initial = resolve(output, 'retained-excel-edited.xlsx');
  await Bun.write(initial, Buffer.from(exchange['explicit-at-excel-edited.xlsx'], 'base64'));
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
    };
    const edit = async (cell: string, input: string) => {
      await ui.goTo(cell); await view.click(ui.formula);
      await view.cdp('Input.dispatchKeyEvent', {type: 'keyDown', key: 'a', code: 'KeyA', modifiers: 4, windowsVirtualKeyCode: 65, commands: ['SelectAll']});
      await view.cdp('Input.dispatchKeyEvent', {type: 'keyUp', key: 'a', code: 'KeyA', modifiers: 4, windowsVirtualKeyCode: 65});
      if (input) await view.type(input); else await view.press('Backspace');
      await view.press('Enter'); await ui.saved();
    };
    const check = async (selected: number, size: number, blocked = false) => {
      const oracle: Record<number, number[]> = {22:[4.69041575982343,66,132,44],49:[7,93,186,98],64:[8,108,216,128],81:[9,125,250,162],100:[10,144,288,200],121:[11,165,330,242],144:[12,188,376,288]};
      const [sqrt,sum,arrayProduct,scalarProduct] = oracle[selected];
      const document = await ui.document(), loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
      expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
      try {
        const cell = (row: number, col: number) => loaded.runtime.snapshot().cell('sheet-1', {row, col});
        const number = (value: number) => ({kind: 'number', value});
        expect([3,6].map(col => cell(1, col)?.value)).toEqual([number(selected), number(selected)]);
        expect(cell(1, 7)?.value).toEqual(number(sqrt));
        expect(cell(1, 8)?.value).toEqual(number(sum));
        expect(cell(1, 15)?.value).toEqual(number(3.3166247903554));
        expect(cell(1, 16)?.value).toEqual(number(arrayProduct));
        expect(cell(1, 17)?.value).toEqual(number(scalarProduct));
        expect(cell(2, 3)).toBeUndefined();
        expect(cell(1, 12)?.value).toEqual(blocked ? {kind: 'error', type: '#SPILL!'} : number(({1:10,2:21,3:33} as Record<number,number>)[size]));
        // Existing Excel-backed spill contract: ROWS sees the blocked anchor's singleton error result.
        expect(cell(1, 13)?.value).toEqual(number(blocked ? 1 : size));
        expect(cell(1, 14)?.value).toEqual(blocked ? {kind: 'error', type: '#SPILL!'} : number(size === 1 ? 10 : 11));
      } finally {loaded.runtime.dispose();}
      return document;
    };
    await open(process.env.MSHEET_EXCEL_EXCHANGE_INPUT ? resolve(process.env.MSHEET_EXCEL_EXCHANGE_INPUT) : initial);
    const before = Number(process.env.MSHEET_EXCEL_EXCHANGE_VALUE ?? 22), spill = Number(process.env.MSHEET_EXCEL_EXCHANGE_SIZE ?? 3);
    if (phase === 'initial') {
      await ui.goTo('D2'); await ui.value('=@(A1:A2)');
      for (const [cell,input] of [['H2','=SQRT(@A1:A3)'],['I2','=SUM(A1:A3)'],['K1','3'],['J1','=SEQUENCE(K1,1,10)'],
        ['M2','=SUM(J1#)'],['N2','=ROWS(J1#)'],['O2','=@J1#'],['P2','=@SQRT(A1:A3)'],['Q2','=SUM(A1:A3*2)'],['R2','=SUM(@A1:A3*2)']]) await edit(cell,input);
    }
    await check(before, spill);
    await ui.goTo('H2'); await Bun.write(resolve(output, 'imported.png'), await view.screenshot({format:'png'}));
    const selected = ({22:49,64:81,100:121} as Record<number,number>)[before];
    await edit('A2', String(selected)); await check(selected, spill);
    await edit('K1', '1'); await check(selected, 1);
    await edit('J3', 'blocked'); await edit('K1', '3'); await check(selected, 3, true);
    await edit('J3', ''); await check(selected, 3);
    await ui.goTo('H2'); await view.press('z', {modifiers:['Meta']}); await ui.saved(); await check(selected, 3, true);
    await view.press('z', {modifiers:['Meta','Shift']}); await ui.saved(); await check(selected, 3);
    const command = async (id: string, query: string) => {
      await view.click('[data-testid="workbook-command-toolbar"] button[aria-label^="Search commands"]');
      await view.click('[data-testid="command-finder-input"]'); await view.type(query);
      await ui.wait(`!!document.querySelector('[role="option"][data-command-id="${id}"]:not(:disabled)')`);
      await view.evaluate(`document.querySelector('[role="option"][data-command-id="${id}"]').scrollIntoView({block:'nearest'})`);
      await view.click(`[role="option"][data-command-id="${id}"]`);
    };
    for (const [extension,id,query] of [['msheet','file-save-copy','save copy'],['xlsx','file-download-xlsx','download xlsx']]) {
      await command(id,query);
      const deadline = Date.now()+8000;
      while (!(await readdir(downloads)).some(file => file.endsWith('.'+extension)) && Date.now()<deadline) await Bun.sleep(50);
      expect((await readdir(downloads)).filter(file => file.endsWith('.'+extension))).toHaveLength(1);
    }
    for (const extension of ['msheet','xlsx']) {
      const file = (await readdir(downloads)).find(file => file.endsWith('.'+extension))!;
      await open(resolve(downloads,file)); await check(selected,3);
      const continued = ({49:64,81:100,121:144} as Record<number,number>)[selected];
      await edit('A2', String(continued)); await check(continued,3);
      await ui.goTo('H2'); await Bun.write(resolve(output,`reopened-${extension}.png`),await view.screenshot({format:'png'}));
    }
  } finally {server.server.stop(true);}
}, 90000);
