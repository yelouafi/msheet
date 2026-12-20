import {clickWorkbookButton, runMenuCommand, waitForMenuCommandEnabled} from "./workbook-test-controls";
import {test} from "bun:test";
import {origin, waitForExpression, ensureWebviewTmpDir, captureFailure, pressKey} from "./harness";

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
    // Excel's RefEdit: with the range field focused, a real click on a grid cell reaches the grid through the modal's
    // backdrop, starts the pick and collapses the dialog to the field's strip; Escape cancels it and restores the draft.
    await waitForExpression(view, `document.activeElement?.getAttribute('data-testid')`, "workbook-create-table-range");
    const [x, y] = await view.evaluate(`(() => {const rect = document.querySelector('[data-testid="workbook-grid"]').getBoundingClientRect(); // A cell the dialog does not cover: the left column, near the bottom of the grid.
      return [Math.round(rect.left + 80), Math.round(rect.bottom - 40)];})()`) as [number, number];
    await view.click(x, y);
    await waitForExpression(view, `(() => {const input = document.querySelector('[data-testid="workbook-create-table-range"]');
      return String(!!document.querySelector('[role="dialog"][data-collapsed]') && input?.dataset.picking === 'true' && /^=\\$[A-Z]+\\$[0-9]+$/.test(input.value)
        && !document.querySelector('[role="dialog"] button[type="submit"]'));})()`, "true");
    await Bun.write(new URL('../../../../.tmp/9cd/create-table-collapsed-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await pressKey(view, "Escape");
    await waitForExpression(view, `!document.querySelector('[role="dialog"][data-collapsed]') && document.querySelector('[data-testid="workbook-create-table-range"]')?.value === '=$A$1:$B$3'
      && document.activeElement?.getAttribute('data-testid') === 'workbook-create-table-range'`, "true");
    await view.evaluate(`document.querySelector('[role="dialog"] button[type="submit"]').click()`);
    await waitForExpression(view, `!document.querySelector('[role="dialog"]') && document.querySelectorAll('button[data-testid^="workbook-table-filter-"]').length === 2 && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-create-table-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.click('button[aria-label="Undo"]');
    await waitForExpression(view, `document.querySelectorAll('button[data-testid^="workbook-table-filter-"]').length === 0 && document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Name'`, "true");
    await view.click('button[aria-label="Redo"]');
    await waitForMenuCommandEnabled(view, "table-options", true);
    await runMenuCommand(view, "table-options");
    const panel = '[data-testid="workbook-table-design-panel"]';
    await waitForExpression(view, `!!document.querySelector('${panel}')`, "true");
    await view.evaluate(`(() => {
      const input = document.querySelector('${panel} [data-testid="workbook-table-name"]'); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'Sales'); input.dispatchEvent(new Event('input', {bubbles: true}));
      input.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}));
    })()`);
    await waitForExpression(view, `document.querySelector('${panel} [data-testid="panel-target"]')?.textContent.startsWith('Sales ·') && !document.querySelector('${panel} input[type="checkbox"]').disabled`, "true");
    await view.evaluate(`document.querySelectorAll('${panel} input[type="checkbox"]')[1].click()`);
    await waitForExpression(view, `document.querySelectorAll('${panel} input[type="checkbox"]')[1]?.checked && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.evaluate(`(() => {const order = document.querySelector('${panel} select[aria-label="Order 1"]'); order.value = 'desc'; order.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await view.evaluate(`Array.from(document.querySelectorAll('${panel} button')).find(button => button.textContent === 'Apply').click()`);
    await waitForExpression(view, `!document.querySelector('${panel} select').disabled && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus(); grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'ArrowDown', bubbles: true, cancelable: true}));})()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'B'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-table-controls-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.evaluate(`Array.from(document.querySelectorAll('${panel} button')).find(button => button.textContent === 'Convert to range').click()`);
    await waitForExpression(view, `!document.querySelector('${panel}') && document.querySelectorAll('button[data-testid^="workbook-table-filter-"], button[data-testid^="workbook-range-filter-"]').length === 0`, "true");
    await view.click('button[aria-label="Undo"]');
    await waitForMenuCommandEnabled(view, "table-options", true);
    await runMenuCommand(view, "table-options");
    await waitForExpression(view, `document.querySelector('${panel} [data-testid="workbook-table-name"]')?.value === 'Sales' && document.querySelectorAll('button[data-testid^="workbook-table-filter-"]').length === 2`, "true");
  } catch (error) {await captureFailure(view, "workbook-create-table"); throw error;}
}, 30_000);
