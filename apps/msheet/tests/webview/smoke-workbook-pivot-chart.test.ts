import {test} from "bun:test";
import {resolve} from "node:path";
import {origin, waitForExpression, captureFailure, ensureWebviewTmpDir, ROOT_DIR} from "./harness";
test("replacement PivotChart creation and conversion persist", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/?workbookRuntime=1");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-open-file"]')`, "true");
    await view.evaluate(`(async () => {
      const {createWorkbookSession} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/session/src/index.ts');
      const {RuntimeMsheetFormatAdapter} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/msheet-format/src/runtime-msheet-adapter.ts');
      const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), sheetId = 'sheet-1';
      await session.execute({kind: 'cells.write', sheetId, writes: [['Month', 'Sales'], ['Jan', '10'], ['Feb', '20']]
        .flatMap((row, r) => row.map((input, col) => ({row: r + 10, col, input})))});
      const outcome = await session.execute({kind: 'pivot.create', name: 'Report', sheetId, anchor: {row: 0, col: 0},
        source: {kind: 'range', sheetId, range: {start: {row: 10, col: 0}, end: {row: 12, col: 1}}, fieldIds: ['month', 'sales'], refreshPolicy: 'manual'},
        definition: {rowFieldIds: ['month'], columnFieldIds: [], filters: [], measures: [{id: 'sales', sourceFieldId: 'sales', caption: 'Sales', summarizeBy: 'sum'}]}});
      if (outcome.status !== 'committed') throw new Error(JSON.stringify(outcome));
      const {bytes} = await new RuntimeMsheetFormatAdapter({}).export(session.snapshot().workbook.document()); session.dispose();
      const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(new File([bytes], 'Pivot.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);



    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-pivot-panel"]')`, "true");
    await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="workbook-pivot-panel"] button')).find(button => button.textContent === 'Insert PivotChart').click()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-chart-object-1"]') && !!document.querySelector('[data-testid="pivot-chart-managed-data"]')`, "true");
    await waitForExpression(view, `!!document.querySelector('[data-testid="pivot-chart-field-object-1-axis:0:month"]')`, "true");
    await view.click('[data-testid="pivot-chart-field-object-1-axis:0:month"]');
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-pivot-panel"]') && !document.querySelector('[data-testid="workbook-chart-editor-panel"]')`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-pivot-chart-fields-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.click('[data-testid="workbook-chart-object-1"]');
    await waitForExpression(view, `!!document.querySelector('[data-testid="pivot-chart-convert"]')`, "true");
    await view.click('[data-testid="pivot-chart-convert"]');
    await waitForExpression(view, `!document.querySelector('[data-testid="pivot-chart-managed-data"]') && !!document.querySelector('[data-testid="workbook-chart-object-1"]')`, "true");
    await waitForExpression(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-pivot-chart-convert-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.navigate(origin + "/?workbookRuntime=1");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-chart-object-1"]')`, "true");
    await view.click('[data-testid="workbook-chart-object-1"]');
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-chart-editor-panel"]') && !document.querySelector('[data-testid="pivot-chart-managed-data"]')`, "true");
  } catch (error) {await captureFailure(view, "workbook-pivot-chart"); throw error;}
}, 60_000);
