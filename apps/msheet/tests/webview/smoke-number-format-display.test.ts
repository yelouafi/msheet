import {expect, test} from 'bun:test';
import {mkdir, readdir, rm} from 'node:fs/promises';
import {resolve} from 'node:path';
import {createWorkbookRuntime} from '@msheet/workbook-runtime';
import {RuntimeMsheetFormatAdapter} from '@msheet/msheet-format/runtime';
import {startCompiledWorkbookServer} from './compiled-workbook-server';
import {nativeWorkbookBrowser} from './native-browser';

for (const width of [1440, 900]) test(`compiled number-format whitespace: preview/grid/print and file reopen at ${width}px`, async () => {
  const output = resolve(import.meta.dir, `../../../../.tmp/ux/number-format-display/${width}`);
  const downloads = resolve(output, 'downloads');
  await rm(downloads, {recursive: true, force: true}); await mkdir(downloads, {recursive: true});
  const runtime = createWorkbookRuntime({rows: 10, cols: 5, settings: {locale: 'en-US'}}, error => {throw error;});
  const source = resolve(output, 'Whitespace.msheet');
  try {
    await runtime.execute({kind: 'cells.write', sheetId: 'sheet-1', writes: [
      {row: 0, col: 0, input: '=-296.49'}, {row: 1, col: 0, input: '1347.56'}, {row: 2, col: 0, input: '0'},
    ]});
    await Bun.write(source, (await new RuntimeMsheetFormatAdapter({}).export(runtime.snapshot().document())).bytes);
  } finally {runtime.dispose();}
  const server = await startCompiledWorkbookServer();
  await using view = new Bun.WebView({width, height: 900, dataStore: 'ephemeral', backend: {type: 'chrome', url: false}});
  try {
    const ui = await nativeWorkbookBrowser(view, server.origin);
    await view.cdp('Browser.setDownloadBehavior', {behavior: 'allow', downloadPath: downloads});
    await view.evaluate(`(() => {window.__numberFormatPaint = [];
      const fillText = CanvasRenderingContext2D.prototype.fillText;
      CanvasRenderingContext2D.prototype.fillText = function(...args) {
        window.__numberFormatPaint.push({text: String(args[0]), color: String(this.fillStyle)});
        return fillText.apply(this, args);
      };})()`);
    const open = async (path: string) => {
      const previous = await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`);
      const {root} = await view.cdp('DOM.getDocument');
      const {nodeId} = await view.cdp('DOM.querySelector', {nodeId: root.nodeId, selector: '[data-testid="workbook-open-file"]'});
      await view.cdp('DOM.setFileInputFiles', {nodeId, files: [path]});
      await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId !== ${JSON.stringify(previous)}`);
      await ui.saved();
    };
    const command = async (id: string, query: string) => {
      await view.click('[data-testid="workbook-command-toolbar"] button[aria-label^="Search commands"]');
      await view.click('[data-testid="command-finder-input"]');
      await view.type(query);
      await ui.wait(`!!document.querySelector('[role="option"][data-command-id="${id}"]:not(:disabled)')`);
      await view.evaluate(`document.querySelector('[role="option"][data-command-id="${id}"]').scrollIntoView({block: 'nearest'})`);
      await view.click(`[role="option"][data-command-id="${id}"]`);
      await ui.wait(`!document.querySelector('[data-testid="command-finder-layer"]')`);
    };
    const pattern = '#,##0.00_ ;[Red]\\-#,##0.00\\ ';
    const expected = ['-296.49 ', '1,347.56 ', '0.00 '];
    const paint = async () => {
      for (const text of expected) await ui.wait(`window.__numberFormatPaint.some(item => item.text === ${JSON.stringify(text)})`);
      await ui.wait(`window.__numberFormatPaint.some(item => item.text === '-296.49 ' && item.color === '#ff0000')`);
    };
    const print = async () => {
      await command('print', 'print');
      await ui.wait(`document.querySelector('[data-testid="print-preview"]')?.getAttribute('aria-busy')`, 'false');
      expect(await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="print-cell-text"] span')).map(node => node.textContent)`)).toEqual(expected);
      await Bun.write(resolve(output, 'print.png'), await view.screenshot({format: 'png'}));
      await view.press('Escape');
      await ui.wait(`!document.querySelector('[data-testid="print-preview"]')`);
    };
    await open(source); await ui.goTo('A1:A3');
    const before = await ui.document();
    await view.click('[data-testid="workbook-number-format"]');
    await view.evaluate(`document.querySelector('[role="menu"] button[role="menuitem"]').scrollIntoView({block: 'nearest'})`);
    await view.click('[role="menu"] button[role="menuitem"]');
    await view.click('[data-testid="workbook-number-format-pattern"]');
    await view.type(pattern);
    await ui.wait(`document.querySelector('[data-testid="workbook-number-format-preview"]')?.textContent`, '-296.49 ');
    await ui.wait(`getComputedStyle(document.querySelector('[data-testid="workbook-number-format-preview"]')).whiteSpace`, 'pre');
    await ui.wait(`getComputedStyle(document.querySelector('[data-testid="workbook-number-format-preview"]')).color`, 'rgb(255, 0, 0)');
    expect(await ui.document()).toEqual(before);
    await Bun.write(resolve(output, 'preview.png'), await view.screenshot({format: 'png'}));
    await view.press('Enter'); await ui.saved(); await paint();
    await Bun.write(resolve(output, 'grid.png'), await view.screenshot({format: 'png'}));
    await print();
    const formatted = await ui.document();
    const sheetId = formatted.sheetOrder[0];
    expect(formatted.sheets[sheetId].cells.map(cell => cell.data.format?.displayFormat)).toEqual([pattern, pattern, pattern]);
    expect(formatted.sheets[sheetId].cells.map(cell => cell.data.content)).toEqual(before.sheets[sheetId].cells.map(cell => cell.data.content));
    for (const [extension, id, query] of [['msheet', 'file-save-copy', 'save copy'], ['xlsx', 'file-download-xlsx', 'download xlsx']] as const) {
      await command(id, query);
      let files: string[] = [];
      const deadline = Date.now() + 8000;
      do {files = (await readdir(downloads)).filter(name => name.endsWith('.' + extension)); if (files.length) break; await Bun.sleep(50);} while (Date.now() < deadline);
      expect(files).toHaveLength(1);
      await view.evaluate(`window.__numberFormatPaint = []`);
      await open(resolve(downloads, files[0])); await paint(); await print();
      const reopened = await ui.document(), reopenedId = reopened.sheetOrder[0];
      expect(reopened.sheets[reopenedId].cells.map(cell => cell.data.format?.displayFormat)).toEqual([pattern, pattern, pattern]);
      expect(reopened.sheets[reopenedId].cells.map(cell => cell.data.content)).toEqual(formatted.sheets[sheetId].cells.map(cell => cell.data.content));
      if (extension === 'msheet') expect(reopened).toEqual(formatted);
    }
  } catch (error) {
    await Bun.write(resolve(output, 'failure.png'), await view.screenshot({format: 'png'}));
    throw error;
  } finally {server.server.stop(true);}
}, 60000);
