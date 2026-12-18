import {clickWorkbookButton, failNextLibraryOperation, readMenuCommand, runMenuCommand} from "./workbook-test-controls";
import {expect, test} from "bun:test";
import {origin, waitForExpression, ensureWebviewTmpDir, captureFailure} from "./harness";
import {pageShortcutTitle} from "./workbook-shortcut-labels";

test("replacement workspace saves independently and restores after reload", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 800, height: 600, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await failNextLibraryOperation(view, "save");
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', '42');
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));
    })()`);
    await waitForExpression(view, `!!document.querySelector('[role="alert"]')`, "true");
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Retry save').click()`);
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    // Current autosave must not create the obsolete persistence database.
    expect(await view.evaluate(`indexedDB.databases().then(databases => databases.some(database => database.name === 'msheet-persistence'))`)).toBe(false);
    await view.navigate(origin + "/");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'F2', bubbles: true, cancelable: true}));
    })()`);
    await waitForExpression(view, `!!document.querySelector('textarea')`, "true");
    expect(await view.evaluate(`document.querySelector('textarea').value`)).toBe("42");
    expect(await view.evaluate(`performance.getEntriesByType('resource').some(entry => entry.name.includes('/store/spreadsheet-store'))`)).toBe(false);
    await view.evaluate(`(() => {
      const input = document.querySelector('textarea[aria-label="Formula bar"]'); input.focus();
      Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value').set.call(input, '=4+5');
      input.dispatchEvent(new Event('input', {bubbles: true}));
    })()`);
    expect(await view.evaluate(`document.activeElement?.getAttribute('aria-label')`)).toBe("Formula bar");
    await view.evaluate(`document.activeElement.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `document.activeElement?.dataset.testid === 'workbook-grid'`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.navigate(origin + "/");
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '=4+5'`, "true");
    await view.evaluate(`document.querySelector('button[aria-label="Add sheet"]').click()`);
    await waitForExpression(view, `document.querySelectorAll('[role="tab"]').length === 2`, "true");
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', '17');
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));
    })()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '17' && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.navigate(origin + "/");
    await waitForExpression(view, `document.querySelectorAll('[role="tab"]').length === 2`, "true");
    await view.evaluate(`Array.from(document.querySelectorAll('[role="tab"]')).find(tab => tab.textContent === 'Sheet2').click()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '17'`, "true");
    await view.evaluate(`document.querySelector('[role="tab"][aria-selected="true"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'F2', bubbles: true, cancelable: true}))`);
    await view.evaluate(`(() => {
      const input = document.querySelector('input[aria-label="Rename sheet"]');
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'Budget');
      input.dispatchEvent(new Event('input', {bubbles: true}));
    })()`);
    await view.evaluate(`document.querySelector('input[aria-label="Rename sheet"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `Array.from(document.querySelectorAll('[role="tab"]')).some(tab => tab.textContent === 'Budget') && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Sheet actions').click()`);
    await view.evaluate(`Array.from(document.querySelectorAll('[role="menuitem"]')).find(button => button.textContent === 'Tab color…').click()`);
    await view.evaluate(`(() => {
      const input = document.querySelector('input[data-testid="sheet-tab-color-custom"]');
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, '#ff0000');
      input.dispatchEvent(new Event('input', {bubbles: true}));
    })()`);
    await view.evaluate(`document.querySelector('input[data-testid="sheet-tab-color-custom"]').closest('form').requestSubmit()`);
    await waitForExpression(view, `document.querySelector('[role="tab"][aria-selected="true"] [data-color="#ff0000"]') !== null`, "true");
    await waitForExpression(view, `!document.querySelector('[role="dialog"]')`, "true");
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Sheet actions').click()`);
    await view.evaluate(`Array.from(document.querySelectorAll('[role="menuitem"]')).find(button => button.textContent === 'Delete sheet').click()`);
    await waitForExpression(view, `!!document.querySelector('[role="dialog"]')`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-delete-dialog-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.evaluate(`Array.from(document.querySelector('[role="dialog"]').querySelectorAll('button')).find(button => button.textContent === 'Delete sheet').click()`);
    await waitForExpression(view, `document.querySelectorAll('[role="tab"]').length === 1`, "true");
    await view.click('button[aria-label="Undo"]');
    await waitForExpression(view, `document.querySelectorAll('[role="tab"]').length === 2`, "true");
    await view.evaluate(`(() => {
      Array.from(document.querySelectorAll('[role="tab"]')).find(tab => tab.textContent === 'Budget').click();
    })()`);
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Sheet actions').click()`);
    await view.evaluate(`Array.from(document.querySelectorAll('[role="menuitem"]')).find(button => button.textContent === 'Move or copy…').click()`);
    await waitForExpression(view, `document.querySelector('[role="dialog"] h2')?.textContent === 'Move or copy'`, "true");
    await view.evaluate(`(() => {const select = document.querySelector('select[aria-label="Position"]'); select.value = 'sheet-1'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await Bun.write(new URL('../../../../.tmp/workbook-move-copy-dialog-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.evaluate(`document.querySelector('[role="dialog"]').requestSubmit()`);
    await waitForExpression(view, `document.querySelector('[role="tab"]')?.textContent === 'Budget'`, "true");
    const bold = await pageShortcutTitle(view, "Bold", "format-bold");
    await view.evaluate(`document.querySelector('button[aria-label="${bold}"]').click()`);
    await waitForExpression(view, `document.querySelector('button[aria-label="${bold}"]')?.getAttribute('aria-pressed') === 'true'`, "true");
    await view.evaluate(`document.querySelector('button[aria-label="Align center"]').click()`);
    await waitForExpression(view, `document.querySelector('button[aria-label="Align center"]')?.getAttribute('aria-pressed') === 'true' && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await clickWorkbookButton(view, "Borders");
    await clickWorkbookButton(view, "Outside borders");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.evaluate(`document.querySelector('[data-testid="workbook-grid"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'ArrowDown', bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === ''`, "true");
    await runMenuCommand(view, "border-style-options");
    await view.evaluate(`(() => {
      const details = document.querySelector('[data-testid="workbook-border-style-controls-panel"]');
      const stroke = details.querySelector('select'); stroke.value = 'double'; stroke.dispatchEvent(new Event('change', {bubbles: true}));
      const input = details.querySelector('input'); Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, '#ff0000');
      input.dispatchEvent(new Event('input', {bubbles: true}));
    })()`);
    await view.evaluate(`document.querySelector('[data-testid="workbook-border-style-controls-panel"] form').requestSubmit()`);
    await Bun.write(new URL('../../../../.tmp/workbook-border-style-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.evaluate(`document.querySelector('[data-testid="workbook-border-style-controls-panel"] select').dispatchEvent(new KeyboardEvent('keydown', {key: 'Escape', bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `!document.querySelector('[role="dialog"][data-testid="workbook-border-style-controls-panel"]')`, "true");
    await clickWorkbookButton(view, "Borders");
    await clickWorkbookButton(view, "Outside borders");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.evaluate(`document.querySelector('[data-testid="workbook-grid"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'ArrowDown', bubbles: true, cancelable: true}))`);
    await runMenuCommand(view, "text-style-options");
    await view.evaluate(`(() => {
      const details = document.querySelector('[data-testid="workbook-font-color-controls-panel"]');
      const input = details.querySelector('input[aria-label="Background color"]'); Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, '#ffff00');
      input.dispatchEvent(new Event('input', {bubbles: true}));
    })()`);
    await view.evaluate(`document.querySelector('input[aria-label="Background color"]').closest('form').requestSubmit()`);
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-font-color-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    // Applying a field closed the text style popover.
    await waitForExpression(view, `!document.querySelector('[role="dialog"][data-testid="workbook-font-color-controls-panel"]')`, "true");
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', '1\\t2');
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));
    })()`);
    await runMenuCommand(view, "merge-all");
    await waitForExpression(view, `document.querySelector('[role="dialog"] h2')?.textContent === 'Merge cells'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-merge-confirmation-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.evaluate(`Array.from(document.querySelector('[role="dialog"]').querySelectorAll('button')).find(button => button.textContent === 'Merge and discard contents').click()`);
    await waitForExpression(view, `!document.querySelector('[role="dialog"]')`, "true");
    expect((await readMenuCommand(view, "split-cells")).enabled).toBe(true);
    await runMenuCommand(view, "view-freeze-top-row");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await runMenuCommand(view, "view-gridlines");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    expect((await readMenuCommand(view, "view-gridlines")).checked).toBe("false");
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="workbook-formula-bar"] input'); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'D1'); input.dispatchEvent(new Event('input', {bubbles: true}));
      input.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}));
    })()`);
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-formula-bar"] input')?.value === 'D1'`, "true");
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', 'Name\\tAmount\\nA\\t1\\nB\\t2');
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));
    })()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Name'`, "true");
    await runMenuCommand(view, "clear-content");
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === ''`, "true");
    await view.click('button[aria-label="Undo"]');
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Name'`, "true");
    await clickWorkbookButton(view, "Create filter");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-table-filter-3"]') && !!document.querySelector('[data-testid="workbook-table-filter-4"]')`, "true");
    await view.evaluate(`document.querySelector('[data-testid="workbook-table-filter-3"]').click()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-table-filter-menu"]')`, "true");
    await view.evaluate(`document.querySelector('[data-testid="workbook-table-filter-auto-apply"]').click()`);
    await view.evaluate(`document.querySelector('[data-testid="workbook-table-filter-value-0"] input').click()`);
    await Bun.write(new URL('../../../../.tmp/workbook-value-filter-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.evaluate(`document.querySelector('[data-testid="workbook-table-filter-apply"]').click()`);
    await waitForExpression(view, `!document.querySelector('[data-testid="workbook-table-filter-menu"]') && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-persistence-browser.png', import.meta.url), await view.screenshot({format: "png"}));
  } catch (error) {await captureFailure(view, "workbook-persistence"); throw error;}
}, 30_000);
