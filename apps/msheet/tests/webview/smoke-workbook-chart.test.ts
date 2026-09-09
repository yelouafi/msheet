import {test} from "bun:test";
import {resolve} from "node:path";
import {origin, waitForExpression, captureFailure, ensureWebviewTmpDir, ROOT_DIR} from "./harness";
test("replacement grid renders imported charts, selects/deletes and restores with undo", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/?workbookRuntime=1");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-open-file"]')`, "true");
    await view.evaluate(`(async () => {
      const {createWorkbookSession} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/session/src/index.ts');
      const {RuntimeMsheetFormatAdapter} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/msheet-format/src/runtime-msheet-adapter.ts');
      const session = createWorkbookSession({rows: 100, cols: 30}, () => {});
      await session.pasteText('Month\\tSales\\nJan\\t10\\nFeb\\t20\\nMar\\t35');
      await session.execute({kind: 'chart.create', definition: {sheetId: 'sheet-1', name: 'Revenue', zIndex: 1,
        anchor: {cell: {row: 1, col: 3}, offsetX: 10, offsetY: 4, width: 520, height: 340},
        chart: {title: 'Monthly revenue', source: {kind: 'range', sheetId: 'sheet-1', orientation: 'columns', range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}}}}});
      const {bytes} = await new RuntimeMsheetFormatAdapter({}).export(session.snapshot().workbook.document()); session.dispose();
      const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(new File([bytes], 'Charts.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
    await waitForExpression(view, `document.querySelector('[data-testid="chart-bar-object-1-0-2"]')?.getAttribute('data-value') === '35'`, "true");
    await waitForExpression(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    await view.navigate(origin + "/?workbookRuntime=1");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-chart-object-1"]')`, "true");
    await view.click('[data-testid="workbook-chart-object-1"]');
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-chart-object-1"]')?.getAttribute('data-selected') === 'true'`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-chart-object-1"]')?.textContent.includes('40') && !document.querySelector('[data-testid="workbook-chart-object-1"]')?.textContent.includes('General')`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-chart-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.evaluate(`document.activeElement.dispatchEvent(new KeyboardEvent('keydown', {key: 'Delete', bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `!document.querySelector('[data-testid="workbook-chart-object-1"]')`, "true");
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Undo').click()`);
    await waitForExpression(view, `document.querySelector('[data-testid="chart-bar-object-1-0-2"]')?.getAttribute('data-value') === '35'`, "true");
  } catch (error) {await captureFailure(view, "workbook-chart"); throw error;}
}, 30_000);
test("replacement toolbar inserts a focused chart and persists it", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/?workbookRuntime=1");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus(); const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', 'Month\\tSales\\nJan\\t10\\nFeb\\t20'); grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));})()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Month'`, "true");
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Insert chart').click()`);
    await waitForExpression(view, `document.activeElement === document.querySelector('[data-testid="workbook-chart-object-1"]') && document.querySelector('[data-testid="chart-bar-object-1-0-1"]')?.getAttribute('data-value') === '20'`, "true");
    await waitForExpression(view, `!!document.querySelector('[data-testid="chart-editor-title-input"]')`, "true");
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="chart-editor-title-input"]'); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'Edited revenue');
      input.dispatchEvent(new Event('input', {bubbles: true}));
    })()`);
    await view.evaluate(`document.querySelector('[data-testid="chart-editor-title-input"]').blur()`);
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-chart-object-1"]')?.textContent.includes('Edited revenue')`, "true");
    await waitForExpression(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    await view.evaluate(`(() => {
      const object = document.querySelector('[data-testid="workbook-chart-object-1"]');
      window.__chartBeforeDrag = {left: parseFloat(object.style.left), top: parseFloat(object.style.top)};
      // Synthetic browser events do not register a native active pointer.
      object.setPointerCapture = () => {};
      object.dispatchEvent(new PointerEvent('pointerdown', {bubbles: true, cancelable: true, button: 0, pointerId: 9, clientX: 400, clientY: 300}));
      delete object.setPointerCapture;
      object.dispatchEvent(new PointerEvent('pointermove', {bubbles: true, pointerId: 9, clientX: 480, clientY: 340}));
    })()`);
    await waitForExpression(view, `parseFloat(document.querySelector('[data-testid="workbook-chart-object-1"]').style.left) === window.__chartBeforeDrag.left + 80`, "true");
    await view.evaluate(`document.querySelector('[data-testid="workbook-chart-object-1"]').dispatchEvent(new PointerEvent('pointerup', {bubbles: true, pointerId: 9, clientX: 480, clientY: 340}))`);
    await waitForExpression(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    await view.evaluate(`(() => {
      const object = document.querySelector('[data-testid="workbook-chart-object-1"]'); object.setPointerCapture = () => {};
      object.querySelector('[data-testid="workbook-chart-resize-object-1-se"]').dispatchEvent(new PointerEvent('pointerdown', {bubbles: true, cancelable: true, button: 0, pointerId: 10, clientX: 700, clientY: 600}));
      delete object.setPointerCapture;
      object.dispatchEvent(new PointerEvent('pointermove', {bubbles: true, pointerId: 10, clientX: 760, clientY: 630}));
    })()`);
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-chart-object-1"]').style.width === '580px'`, "true");
    await view.evaluate(`document.querySelector('[data-testid="workbook-chart-object-1"]').dispatchEvent(new PointerEvent('pointerup', {bubbles: true, pointerId: 10, clientX: 760, clientY: 630}))`);
    await waitForExpression(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-chart-insert-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.navigate(origin + "/?workbookRuntime=1");
    await waitForExpression(view, `document.querySelector('[data-testid="chart-bar-object-1-0-1"]')?.getAttribute('data-value') === '20' && document.querySelector('[data-testid="workbook-chart-object-1"]')?.style.width === '580px'`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-chart-object-1"]')?.textContent.includes('Edited revenue')`, "true");
  } catch (error) {await captureFailure(view, "workbook-chart-insertion"); throw error;}
}, 30_000);
