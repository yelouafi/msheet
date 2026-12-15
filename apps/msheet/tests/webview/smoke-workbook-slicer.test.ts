import {test} from "bun:test";
import {resolve} from "node:path";
import {origin, waitForExpression, captureFailure, ensureWebviewTmpDir, ROOT_DIR} from "./harness";
import {openPanelSection} from "./workbook-test-controls";
test("replacement slicer filters and persists its selection", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-open-file"]')`, "true");
    await view.evaluate(`(async () => {
      const {createWorkbookSession} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/session/src/runtime.ts');
      const {RuntimeMsheetFormatAdapter} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/msheet-format/src/runtime-msheet-adapter.ts');
      const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), sheetId = 'sheet-1';
      await session.execute({kind: 'cells.write', sheetId, writes: [['Month', 'Sales'], ['Jan', '10'], ['Feb', '20']]
        .flatMap((row, r) => row.map((input, col) => ({row: r + 10, col, input})))});
      const outcome = await session.execute({kind: 'pivot.create', name: 'Report', sheetId, anchor: {row: 0, col: 0},
        source: {kind: 'range', sheetId, range: {start: {row: 10, col: 0}, end: {row: 12, col: 1}}, fieldIds: ['month', 'sales'], refreshPolicy: 'manual'},
        definition: {rowFieldIds: ['month'], columnFieldIds: [], filters: [], measures: [{id: 'sales', sourceFieldId: 'sales', caption: 'Sales', summarizeBy: 'sum'}]}});
      if (outcome.status !== 'committed') throw new Error(JSON.stringify(outcome));
      const second = await session.execute({kind: 'pivot.create', name: 'Other report', sheetId, anchor: {row: 5, col: 0},
        source: {kind: 'existing', sourceId: 'pivot-source-1'},
        definition: {rowFieldIds: ['month'], columnFieldIds: [], filters: [], measures: [{id: 'sales', sourceFieldId: 'sales', caption: 'Sales', summarizeBy: 'sum'}]}});
      if (second.status !== 'committed') throw new Error(JSON.stringify(second));
      const {bytes} = await new RuntimeMsheetFormatAdapter({}).export(session.snapshot().workbook.document()); session.dispose();
      const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(new File([bytes], 'Pivot.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);

    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-insert-slicer"]')`, "true");
    await openPanelSection(view, '[data-testid="workbook-insert-slicer"]');
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-insert-slicer-month"]')`, "true");
    await view.click('[data-testid="workbook-insert-slicer-month"]');
    const root = '[data-testid="workbook-slicer-object-1"]';
    await waitForExpression(view, `document.querySelector('${root}')?.getAttribute('aria-label') === 'Month'`, "true");
    await waitForExpression(view, `document.querySelectorAll('${root} button[aria-pressed]').length === 2`, "true");
    await view.click(root + ' button[aria-pressed]');
    await waitForExpression(view, `document.querySelectorAll('${root} button[aria-pressed="true"]').length === 1`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-slicer-editor"]')`, "true");
    await view.click('[data-testid="workbook-slicer-connection-pivot-2"]');
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-slicer-connection-pivot-2"]')?.checked`, "true");
    await view.click('[data-testid="workbook-slicer-connection-pivot-1"]');
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-slicer-connection-pivot-1"]')?.checked === false`, "true");
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="workbook-slicer-name"]');
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'Monthly filter'); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
    await view.evaluate(`document.querySelector('[data-testid="workbook-slicer-name"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `document.querySelector('${root}')?.getAttribute('aria-label') === 'Monthly filter'`, "true");
    await view.evaluate(`(() => {
      const object = document.querySelector('${root}'); window.__slicerBefore = {left: parseFloat(object.style.left), top: parseFloat(object.style.top)};
      object.setPointerCapture = () => {};
      object.querySelector('[data-testid="workbook-slicer-drag-object-1"]').dispatchEvent(new PointerEvent('pointerdown', {bubbles: true, cancelable: true, button: 0, pointerId: 9, clientX: 450, clientY: 80}));
      delete object.setPointerCapture;
      object.dispatchEvent(new PointerEvent('pointermove', {bubbles: true, pointerId: 9, clientX: 530, clientY: 120}));
    })()`);
    await waitForExpression(view, `parseFloat(document.querySelector('${root}').style.left) === window.__slicerBefore.left + 80`, "true");
    await view.evaluate(`document.querySelector('${root}').dispatchEvent(new PointerEvent('pointerup', {bubbles: true, pointerId: 9, clientX: 530, clientY: 120}))`);
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.evaluate(`(() => {
      const object = document.querySelector('${root}'); object.setPointerCapture = () => {};
      object.querySelector('[data-testid="workbook-slicer-resize-object-1-se"]').dispatchEvent(new PointerEvent('pointerdown', {bubbles: true, cancelable: true, button: 0, pointerId: 10, clientX: 700, clientY: 300}));
      delete object.setPointerCapture;
      object.dispatchEvent(new PointerEvent('pointermove', {bubbles: true, pointerId: 10, clientX: 760, clientY: 330}));
    })()`);
    await waitForExpression(view, `document.querySelector('${root}').style.width === '290px'`, "true");
    await view.evaluate(`document.querySelector('${root}').dispatchEvent(new PointerEvent('pointerup', {bubbles: true, pointerId: 10, clientX: 760, clientY: 330}))`);
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-slicer-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.navigate(origin + "/");
    await waitForExpression(view, `document.querySelectorAll('${root} button[aria-pressed="true"]').length === 1`, "true");
    await waitForExpression(view, `document.querySelector('${root}').style.width === '290px' && document.querySelector('${root}').style.height === '290px' && document.querySelector('${root}').style.left === '296px'`, "true");
    await view.click(root + ' button[aria-pressed]');
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-slicer-connection-pivot-2"]')?.checked === true && document.querySelector('[data-testid="workbook-slicer-connection-pivot-1"]')?.checked === false && document.querySelector('[data-testid="workbook-slicer-name"]')?.value === 'Monthly filter'`, "true");
    await view.click(root + ' button[aria-label="Clear slicer filter"]');
    await waitForExpression(view, `document.querySelectorAll('${root} button[aria-pressed="true"]').length === 2`, "true");
  } catch (error) {await captureFailure(view, "workbook-slicer"); throw error;}
}, 60_000);
