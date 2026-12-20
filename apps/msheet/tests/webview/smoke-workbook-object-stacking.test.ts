import {test} from "bun:test";
import {resolve} from "node:path";
import {origin, waitForExpression, captureFailure, ensureWebviewTmpDir, ROOT_DIR} from "./harness";
import {settleOpenedWorkbook} from "./workbook-test-controls";
test("charts and slicers share authored stacking order and deterministic ties", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-open-file"]')`, "true");
    for (const slicerZIndex of [2, 1, 0]) {
    const previousWorkbook = await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`);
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
      const anchor = {cell: {row: 4, col: 4}, offsetX: 0, offsetY: 0, width: 300, height: 220};
      await session.execute({kind: 'chart.create', definition: {sheetId, name: 'Chart', zIndex: 1, anchor, chart: {type: 'column'}}});
      await session.execute({kind: 'slicer.create', definition: {sheetId, name: 'Slicer', zIndex: ${slicerZIndex}, anchor,
        slicer: {sourceId: 'pivot-source-1', fieldId: 'month', pivotTableIds: ['pivot-1']}}});
      const {bytes} = await new RuntimeMsheetFormatAdapter({}).export(session.snapshot().workbook.document()); session.dispose();
      const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(new File([bytes], 'Pivot.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
      // Each pass opens another Pivot.msheet; after the first, the browser already holds one of that name.
      await settleOpenedWorkbook(view, String(previousWorkbook), {reopen: slicerZIndex === 2 ? undefined : "Keep both"});
      await waitForExpression(view, `document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId !== ${JSON.stringify(previousWorkbook)} && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
      const topId = slicerZIndex >= 1 ? "workbook-slicer-object-2" : "workbook-chart-object-1";
      await waitForExpression(view, `(() => {const element = document.querySelector('[data-testid="${topId}"]'); if (!element) return false;
        const rect = element.getBoundingClientRect(); return document.elementFromPoint(rect.left + 25, rect.top + 20)?.closest('[data-testid="${topId}"]') === element;})()`, "true");
    }
    await Bun.write(new URL('../../../../.tmp/workbook-object-stacking-browser.png', import.meta.url), await view.screenshot({format: "png"}));
  } catch (error) {
    console.error(await view.evaluate(`Array.from(document.querySelectorAll('[data-testid^="workbook-slicer-object-"], [data-testid^="workbook-chart-object-"]')).map(element => {
      const rect = element.getBoundingClientRect(); return {id: element.dataset.testid, zIndex: getComputedStyle(element).zIndex,
        pointerEvents: getComputedStyle(element).pointerEvents, rect: {x: rect.x, y: rect.y, width: rect.width, height: rect.height},
        hit: document.elementFromPoint(rect.left + 25, rect.top + 20)?.outerHTML.slice(0, 500)};
    })`));
    await captureFailure(view, "workbook-object-stacking"); throw error;
  }
}, 60_000);
