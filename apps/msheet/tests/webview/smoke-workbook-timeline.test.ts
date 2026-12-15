import {test} from "bun:test";
import {resolve} from "node:path";
import {origin, waitForExpression, captureFailure, ensureWebviewTmpDir, ROOT_DIR} from "./harness";
import {openPanelSection} from "./workbook-test-controls";
test("replacement timeline creation, range selection and interval persist", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-open-file"]')`, "true");
    await view.evaluate(`(async () => {
      const {createWorkbookSession} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/session/src/runtime.ts');
      const {RuntimeMsheetFormatAdapter} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/msheet-format/src/runtime-msheet-adapter.ts');
      const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), sheetId = 'sheet-1';
      await session.execute({kind: 'cells.write', sheetId, writes: [['Date', 'Sales'], ['2024-01-03', '10'], ['2024-02-07', '20']]
        .flatMap((row, r) => row.map((input, col) => ({row: r + 10, col, input})))});
      const outcome = await session.execute({kind: 'pivot.create', name: 'Report', sheetId, anchor: {row: 0, col: 0},
        source: {kind: 'range', sheetId, range: {start: {row: 10, col: 0}, end: {row: 12, col: 1}}, fieldIds: ['month', 'sales'], refreshPolicy: 'manual'},
        definition: {rowFieldIds: ['month'], columnFieldIds: [], filters: [], measures: [{id: 'sales', sourceFieldId: 'sales', caption: 'Sales', summarizeBy: 'sum'}]}});
      if (outcome.status !== 'committed') throw new Error(JSON.stringify(outcome));
      const {bytes} = await new RuntimeMsheetFormatAdapter({}).export(session.snapshot().workbook.document()); session.dispose();
      const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(new File([bytes], 'Pivot.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);


    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-insert-slicer"]')`, "true");
    await openPanelSection(view, '[data-testid="workbook-insert-slicer"]');
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-insert-timeline-month"]')`, "true");
    await view.click('[data-testid="workbook-insert-timeline-month"]');
    const root = '[data-testid="workbook-slicer-object-1"]';
    await waitForExpression(view, `document.querySelector('${root}')?.getAttribute('aria-label') === 'Date'`, "true");
    await waitForExpression(view, `document.querySelectorAll('${root} button[aria-pressed]').length === 2`, "true");
    await view.click('[data-testid="workbook-timeline-bucket-month:2024-01"]');
    await waitForExpression(view, `document.querySelectorAll('${root} button[aria-pressed="true"]').length === 1`, "true");
    await view.evaluate(`document.querySelector('[data-testid="workbook-timeline-bucket-month:2024-02"]').dispatchEvent(new MouseEvent('click', {bubbles: true, shiftKey: true}))`);
    await waitForExpression(view, `document.querySelectorAll('${root} button[aria-pressed="true"]').length === 2`, "true");
    await view.evaluate(`(() => {const select = document.querySelector('${root} select'); select.value = 'day'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-timeline-bucket-day:2024-01-03"]')`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-timeline-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.navigate(origin + "/");
    await waitForExpression(view, `document.querySelector('${root} select')?.value === 'day' && document.querySelectorAll('${root} button[aria-pressed="true"]').length === 2`, "true");
    await view.click(root + ' button[aria-label="Clear slicer filter"]');
    await waitForExpression(view, `document.querySelector('${root} button[aria-label="Clear slicer filter"]')?.disabled`, "true");
  } catch (error) {await captureFailure(view, "workbook-timeline"); throw error;}
}, 60_000);
