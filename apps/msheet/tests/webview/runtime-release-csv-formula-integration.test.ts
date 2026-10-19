import { test, expect } from "bun:test";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { loadWorkbookRuntime } from "@msheet/workbook-runtime";
import { nativeWorkbookBrowser } from "./native-browser";
import { startCompiledWorkbookServer } from "./compiled-workbook-server";
import { selectDelimitedColumnText } from "./workbook-delimited-import-behavior";
import { captureFailure } from "./harness";
test('combined CSV literal/formula separation and LET hyperlink edits, copy/fill, file reopen and reload', async () => {
  const server = await startCompiledWorkbookServer(), directory = await mkdtemp(join(tmpdir(), 'msheet-phase-close-')), visits: string[] = [];
  const destination = Bun.serve({ hostname: '127.0.0.1', port: 0, fetch(request) { const path = new URL(request.url).pathname; if (path !== '/favicon.ico')
      visits.push(path); return new Response('Controlled integration destination'); } });
  try {
    await using view = new Bun.WebView({ width: 1280, height: 900, backend: { type: 'chrome', url: false }, dataStore: 'ephemeral' });
    try {
      const ui = await nativeWorkbookBrowser(view, server.origin), base = `http://127.0.0.1:${destination.port}`;
      const literal = `=HYPERLINK("${base}/literal","Same")`, bound = '=LET(x,HYPERLINK(B1,"Same"),x)';
      await view.cdp('Browser.setDownloadBehavior', { behavior: 'allow', downloadPath: directory });
      await view.evaluate(`(()=>{window.__integrationOpens=[];const open=window.open.bind(window);window.open=(...args)=>{window.__integrationOpens.push(args[0]);return open(...args);};})()`);
      const file = async (path: string, input = 'workbook-open-file') => { const { root } = await view.cdp('DOM.getDocument'), { nodeId } = await view.cdp('DOM.querySelector', { nodeId: root.nodeId, selector: `[data-testid="${input}"]` }); await view.cdp('DOM.setFileInputFiles', { nodeId, files: [path] }); };
      const csv = join(directory, 'Combined.csv'), rows = [[literal, `${base}/one`, bound], ['00123', `${base}/two`, 'TRUE'], ['', `${base}/three`, '']];
      await Bun.write(csv, rows.map(row => row.map(value => '"' + value.replaceAll('"', '""') + '"').join(',')).join('\n'));
      await file(csv, 'delimited-text-file-input');
      await ui.wait(`!!document.querySelector('[data-testid="delimited-import-dialog"]')`);
      expect(await view.evaluate(`document.querySelector('[data-testid="delimited-import-formulas"]').checked`)).toBe(false);
      for (const col of [0, 2])
        await selectDelimitedColumnText(view, ui, col);
      await view.click('[data-testid="delimited-import-apply"]');
      await ui.wait(`!document.querySelector('[data-testid="delimited-import-dialog"]')`);
      await ui.saved();
      const read = async () => {
        const document = await ui.document(), id = document.sheetOrder.find(id => document.sheets[id].name === 'Combined')!;
        expect(id).toBeDefined();
        const loaded = loadWorkbookRuntime(document, { formulaFunctionPacks: FORMULA_FUNCTION_PACKS }, error => { throw error; });
        expect(loaded.status).toBe('loaded');
        if (loaded.status !== 'loaded')
          throw Error(loaded.message);
        try {
          return { document, id, cells: [[0, 0], [0, 2], [0, 3], [0, 4], [0, 5], [1, 4], [2, 4], [3, 0]].map(([row, col]) => JSON.parse(JSON.stringify(loaded.runtime.snapshot().cell(id, { row, col }) ?? null))) };
        }
        finally {
          loaded.runtime.dispose();
        }
      };
      const edit = async (reference: string, input: string) => { await ui.goTo(reference); await view.click(ui.formula); await view.cdp('Input.dispatchKeyEvent', { type: 'keyDown', key: 'a', code: 'KeyA', modifiers: 4, windowsVirtualKeyCode: 65, commands: ['SelectAll'] }); await view.cdp('Input.dispatchKeyEvent', { type: 'keyUp', key: 'a', code: 'KeyA', modifiers: 4, windowsVirtualKeyCode: 65 }); await view.type(input); await view.press('Enter'); await ui.goTo(reference); await ui.value(input); await ui.saved(); };
      const click = async (row: number, col: number) => { const { x, y } = await ui.cellPoint(row, col); await view.cdp('Input.dispatchMouseEvent', { type: 'mousePressed', x, y, button: 'left', buttons: 1, clickCount: 1, modifiers: 4 }); await view.cdp('Input.dispatchMouseEvent', { type: 'mouseReleased', x, y, button: 'left', buttons: 0, clickCount: 1, modifiers: 4 }); };
      const visited = async (expected: string[]) => { const deadline = Date.now() + 5000; while (visits.length < expected.length && Date.now() < deadline)
        await Bun.sleep(50); expect(visits).toEqual(expected); for (const target of (await view.cdp('Target.getTargets')).targetInfos)
        if (target.url.startsWith(base + '/'))
          await view.cdp('Target.closeTarget', { targetId: target.targetId }); await view.cdp('Page.bringToFront'); };
      const literalState = async (copied = false) => { const state = await read(); for (const [index, value] of [[0, literal], [1, bound], ...(copied ? [[7, literal]] : [])] as [
        number,
        string
      ][]) {
        expect(state.cells[index]).toMatchObject({ value, source: { kind: 'text' } });
        expect(state.cells[index].formulaHyperlinkTarget).toBeUndefined();
      } return state; };
      await literalState();
      await ui.goTo('A1');
      await ui.value("'" + literal);
      await ui.editCell(0, 0);
      await view.press('Enter');
      await ui.saved();
      await literalState();
      await click(0, 0);
      expect(visits).toEqual([]);
      expect(await view.evaluate('window.__integrationOpens')).toEqual([]);
      await edit('D1', '=HYPERLINK(B1,"Same")');
      await edit('E1', bound);
      await edit('F1', '=LEN(E1)');
      expect((await read()).cells[4].value).toEqual({ kind: 'number', value: 4 });
      expect(visits).toEqual([]);
      await click(0, 3);
      await visited(['/one']);
      await click(0, 4);
      await visited(['/one', '/one']);
      const clipboard = async (key: string, command: string) => { await view.cdp('Input.dispatchKeyEvent', { type: 'keyDown', key, code: `Key${key.toUpperCase()}`, modifiers: 4, windowsVirtualKeyCode: key.toUpperCase().charCodeAt(0), commands: [command] }); await view.cdp('Input.dispatchKeyEvent', { type: 'keyUp', key, code: `Key${key.toUpperCase()}`, modifiers: 4, windowsVirtualKeyCode: key.toUpperCase().charCodeAt(0) }); };
      await ui.goTo('A1');
      await clipboard('c', 'Copy');
      await ui.goTo('A4');
      await clipboard('v', 'Paste');
      await ui.saved();
      await view.press('Escape');
      await literalState(true);
      await click(3, 0);
      expect(visits).toHaveLength(2);
      await ui.goTo('E1:E2');
      await view.press('d', { modifiers: ['Control'] });
      await ui.saved();
      await ui.goTo('E1');
      await clipboard('c', 'Copy');
      await ui.goTo('E3');
      await clipboard('v', 'Paste');
      await ui.saved();
      await view.press('Escape');
      expect((await read()).cells[5]).toMatchObject({ input: '=LET(x,HYPERLINK(B2,"Same"),x)', value: 'Same', formulaHyperlinkTarget: `${base}/two` });
      expect((await read()).cells[6]).toMatchObject({ input: '=LET(x,HYPERLINK(B3,"Same"),x)', value: 'Same', formulaHyperlinkTarget: `${base}/three` });
      const before = (await read()).document;
      await edit('B1', `${base}/updated`);
      const after = (await read()).document;
      expect((await read()).cells[3]).toMatchObject({ value: 'Same', formulaHyperlinkTarget: `${base}/updated` });
      await view.press('z', { modifiers: ['Meta'] });
      await ui.saved();
      expect((await read()).document).toEqual(before);
      await view.press('z', { modifiers: ['Meta', 'Shift'] });
      await ui.saved();
      expect((await read()).document).toEqual(after);
      const download = async (name: string) => { const path = join(directory, name), deadline = Date.now() + 8000; do {
        if (await Bun.file(path).exists())
          return path;
        await Bun.sleep(50);
      } while (Date.now() < deadline); throw Error('Missing ' + name); };
      const open = async (path: string) => {
        const previous = await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`);
        await view.press('n', { modifiers: ['Meta'] });
        await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId!==${JSON.stringify(previous)}`);
        const empty = await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`);
        await file(path);
        await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId!==${JSON.stringify(empty)} && !!document.querySelector('[data-testid="workbook-grid"]')`);
        await ui.saved();
        const { id } = await read();
        await view.click(`[role="tab"][data-sheet-id="${id}"]`);
        await ui.goTo('E1');
        await ui.value(bound);
        await literalState(true);
        for (const index of [2, 3])
          expect((await read()).cells[index]).toMatchObject({ value: 'Same', source: { kind: 'formula' }, formulaHyperlinkTarget: `${base}/updated` });
      };
      await view.press('s', { modifiers: ['Meta', 'Shift'] });
      await open(await download('Untitled spreadsheet.msheet'));
      await click(2, 4);
      await visited(['/one', '/one', '/three']);
      await view.click('[aria-controls="app-menu-file"]');
      await ui.wait(`!!document.querySelector('[data-testid="app-menu-submenu-file-download"]')`);
      await view.click('[data-testid="app-menu-submenu-file-download"]');
      await ui.wait(`!!document.querySelector('[data-command-id="file-download-xlsx"]')`);
      await view.click('[data-command-id="file-download-xlsx"]');
      await open(await download('Untitled spreadsheet.xlsx'));
      await click(0, 3);
      await visited(['/one', '/one', '/three', '/updated']);
      await click(0, 4);
      await visited(['/one', '/one', '/three', '/updated', '/updated']);
      await ui.goTo('A4');
      await ui.editCell(3, 0);
      await view.press('Enter');
      await ui.saved();
      await literalState(true);
      await click(3, 0);
      expect(visits).toHaveLength(5);
      const beforeReload = await read();
      await view.reload();
      expect((await read()).document).toEqual(beforeReload.document);
      await view.click(`[role="tab"][data-sheet-id="${beforeReload.id}"]`);
      await ui.goTo('E1');
      await ui.value(bound);
      await literalState(true);
      await click(1, 4);
      await visited(['/one', '/one', '/three', '/updated', '/updated', '/two']);
      await edit('B1', `${base}/reopened`);
      for (const index of [2, 3])
        expect((await read()).cells[index]).toMatchObject({ value: 'Same', formulaHyperlinkTarget: `${base}/reopened` });
      await click(0, 4);
      await visited(['/one', '/one', '/three', '/updated', '/updated', '/two', '/reopened']);
      await Bun.write(new URL('../../../../.tmp/integration/browser.png', import.meta.url), await view.screenshot({ format: 'png' }));
    }
    catch (error) {
      await captureFailure(view, 'csv-formula-integration');
      throw error;
    }
  }
  finally {
    destination.stop(true);
    server.server.stop(true);
    await rm(directory, { recursive: true, force: true });
  }
}, 60000);
