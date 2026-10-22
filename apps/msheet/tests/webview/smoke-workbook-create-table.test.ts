import {clickWorkbookButton, runMenuCommand} from "./workbook-test-controls";
import {test} from "bun:test";
import {origin, waitForExpression, ensureWebviewTmpDir, captureFailure} from "./harness";

test("replacement toolbar creates a table with rendered filter headers", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 800, height: 600, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', 'Name\\tAmount\\nA\\t1\\nB\\t2');
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));
    })()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Name'`, "true");
    await clickWorkbookButton(view, "Create table");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-create-table-range"]')?.value === '=$A$1:$B$3'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-create-table-dialog-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.evaluate(`document.querySelector('[role="dialog"] button[type="submit"]').click()`);
    await waitForExpression(view, `!document.querySelector('[role="dialog"]') && document.querySelectorAll('button[data-testid^="workbook-table-filter-"]').length === 2 && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-create-table-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.click('button[aria-label="Undo"]');
    await waitForExpression(view, `document.querySelectorAll('button[data-testid^="workbook-table-filter-"]').length === 0 && document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Name'`, "true");
    await view.click('button[aria-label="Redo"]');
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-table-controls-panel"]')`, "true");
    await runMenuCommand(view, "table-options");
    await view.evaluate(`(() => {
      const root = document.querySelector('[data-testid="workbook-table-controls-panel"]'), input = root.querySelector('input');
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'Sales'); input.dispatchEvent(new Event('input', {bubbles: true}));
    })()`);
    await view.evaluate(`document.querySelector('[data-testid="workbook-table-controls-panel"] button[type="submit"]').click()`);
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-table-controls-panel"]')?.getAttribute('aria-label') === 'Sales' && !document.querySelector('[data-testid="workbook-table-controls-panel"] input[type="checkbox"]').disabled`, "true");
    await view.evaluate(`document.querySelectorAll('[data-testid="workbook-table-controls-panel"] input[type="checkbox"]')[1].click()`);
    await waitForExpression(view, `document.querySelectorAll('[data-testid="workbook-table-controls-panel"] input[type="checkbox"]')[1]?.checked && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    await view.evaluate(`(() => {const order = document.querySelector('[data-testid="workbook-table-controls-panel"] select[aria-label="Order 1"]'); order.value = 'desc'; order.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="workbook-table-controls-panel"] button')).find(button => button.textContent === 'Sort').click()`);
    await waitForExpression(view, `!document.querySelector('[data-testid="workbook-table-controls-panel"] select').disabled && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus(); grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'ArrowDown', bubbles: true, cancelable: true}));})()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'B'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-table-controls-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="workbook-table-controls-panel"] button')).find(button => button.textContent === 'Convert to range').click()`);
    await waitForExpression(view, `!document.querySelector('[data-testid="workbook-table-controls-panel"]') && document.querySelectorAll('button[data-testid^="workbook-table-filter-"]').length === 2 && document.querySelector('[data-testid="workbook-table-filter-0"]')?.dataset.sorted === 'true'`, "true");
    await view.click('button[aria-label="Undo"]');
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-table-controls-panel"] input')?.value === 'Sales' && document.querySelectorAll('button[data-testid^="workbook-table-filter-"]').length === 2`, "true");
  } catch (error) {await captureFailure(view, "workbook-create-table"); throw error;}
}, 30_000);
