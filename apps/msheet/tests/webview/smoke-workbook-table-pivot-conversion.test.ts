import {expect, test} from "bun:test";
import {resolve} from "node:path";
import {origin, waitForExpression, captureFailure, ensureWebviewTmpDir, ROOT_DIR} from "./harness";

test("Pivot-backed table conversion retains the report through toolbar history, native reopening and refresh", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  const goTo = async (reference: string) => {
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="workbook-formula-bar"] input'); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(reference)});
      input.dispatchEvent(new Event('input', {bubbles: true}));
      input.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}));})()`);
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-formula-bar"] input')?.value`, reference);
  };
  const clickButton = async (text: string) => {
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === ${JSON.stringify(text)} || button.getAttribute('aria-label') === ${JSON.stringify(text)}).click()`);
  };
  const savedDocument = async () => {
    await view.evaluate(`window.__conversionDownload = null`);
    await clickButton("Save a Copy");
    await waitForExpression(view, `!!window.__conversionDownload`, "true");
    return await view.evaluate(`(async () => {
      const {RuntimeMsheetFormatAdapter} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/msheet-format/src/runtime-msheet-adapter.ts');
      const {loadWorkbookRuntime} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/workbook-runtime/src/index.ts');
      const imported = await new RuntimeMsheetFormatAdapter({}).import(new Uint8Array(await window.__conversionDownload.arrayBuffer()));
      const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
      if (loaded.status !== 'loaded') throw new Error(loaded.message);
      try {
        const snapshot = loaded.runtime.snapshot();
        return {document: JSON.stringify(imported.document), tables: Object.keys(imported.document.tables).length,
          sourceKind: Object.values(imported.document.pivotSources)[0].kind,
          sourceValue: snapshot.cell('sheet-1', {row: 1, col: 0}).value.value,
          reportValue: snapshot.cell('sheet-1', {row: 1, col: 6}).value.value};
      } finally {loaded.runtime.dispose();}
    })()`) as {document: string; tables: number; sourceKind: string; sourceValue: number; reportValue: number};
  };
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-open-file"]')`, "true");
    await view.evaluate(`(async () => {
      const {createWorkbookRuntime} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/workbook-runtime/src/index.ts');
      const {RuntimeMsheetFormatAdapter} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/msheet-format/src/runtime-msheet-adapter.ts');
      const runtime = createWorkbookRuntime({rows: 30, cols: 15}, () => {}), sheetId = 'sheet-1';
      const commit = async command => {const result = await runtime.execute(command); if (result.status !== 'committed') throw new Error(JSON.stringify(result));};
      try {
        await commit({kind: 'cells.write', sheetId, writes: [{row: 0, col: 0, input: 'Amount'}, {row: 1, col: 0, input: '10'}]});
        await commit({kind: 'table.create', sheetId, name: 'Sales', start: {row: 0, col: 0}, end: {row: 1, col: 0}});
        const table = runtime.snapshot().tables['table-1'];
        await commit({kind: 'pivot.create', name: 'Report', sheetId, anchor: {row: 0, col: 5},
          source: {kind: 'table', tableId: table.id, refreshPolicy: 'manual'},
          definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: 'sum', caption: 'Total', sourceFieldId: table.columns[0].id, summarizeBy: 'sum'}]}});
        await commit({kind: 'cells.write', sheetId, writes: [{row: 1, col: 0, input: '99'}]});
        const {bytes} = await new RuntimeMsheetFormatAdapter({}).export(runtime.snapshot().document());
        const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
        files.items.add(new File([bytes], 'Conversion.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
      } finally {runtime.dispose();}
      const create = URL.createObjectURL;
      URL.createObjectURL = blob => {window.__conversionDownload = blob; return create(blob);};
      HTMLAnchorElement.prototype.click = function() {};
    })()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-table-controls"]')`, "true");
    const before = await savedDocument();
    expect(before).toMatchObject({tables: 1, sourceKind: "table", sourceValue: 99, reportValue: 10});
    await view.click('[data-testid="workbook-formatting-toolbar"] button[aria-label="More tools"]');
    await view.click('[data-testid="workbook-table-controls"] summary');
    await clickButton("Convert to range");
    await waitForExpression(view, `!document.querySelector('[data-testid="workbook-table-controls"]')`, "true");
    const converted = await savedDocument();
    expect(converted).toMatchObject({tables: 0, sourceKind: "region", sourceValue: 99, reportValue: 10});
    await clickButton("Undo");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-table-controls"]')`, "true");
    expect((await savedDocument()).document).toBe(before.document);
    await clickButton("Redo");
    await waitForExpression(view, `!document.querySelector('[data-testid="workbook-table-controls"]')`, "true");
    expect((await savedDocument()).document).toBe(converted.document);
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(new File([window.__conversionDownload], 'Converted.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-name"]')?.textContent === 'Converted'`, "true");
    expect((await savedDocument()).document).toBe(converted.document);
    await goTo("F1");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-pivot-panel"]')`, "true");
    await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="workbook-pivot-panel"] button')).find(button => button.textContent === 'Refresh').click()`);
    await waitForExpression(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    const refreshed = await savedDocument();
    expect(refreshed).toMatchObject({tables: 0, sourceKind: "region", sourceValue: 99, reportValue: 99});
    await Bun.write(new URL('../../../../.tmp/workbook-table-pivot-conversion-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-open-file"]')`, "true");
    await waitForExpression(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    // Navigation restores native browser APIs, so reinstall the download observation.
    await view.evaluate(`(() => {const create = URL.createObjectURL;
      URL.createObjectURL = blob => {window.__conversionDownload = blob; return create(blob);};
      HTMLAnchorElement.prototype.click = function() {};})()`);
    expect(await savedDocument()).toMatchObject({tables: 0, sourceKind: "region", sourceValue: 99, reportValue: 99});
  } catch (error) {await captureFailure(view, "workbook-table-pivot-conversion-failure"); throw error;}
}, 60_000);
