import {expect, test} from "bun:test";
import {origin, waitForExpression, ensureWebviewTmpDir, captureFailure} from "./harness";

test("replacement workspace saves independently and restores after reload", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 800, height: 600, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await view.evaluate(`(async () => {
      const {IndexedDbPersistenceBackend} = await import('/src/browser-persistence/backend.ts');
      const save = IndexedDbPersistenceBackend.prototype.save;
      IndexedDbPersistenceBackend.prototype.save = async function(raw) {
        IndexedDbPersistenceBackend.prototype.save = save;
        throw new Error('Simulated temporary storage failure');
      };
    })()`);
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', '42');
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));
    })()`);
    await waitForExpression(view, `!!document.querySelector('[role="alert"]')`, "true");
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Retry save').click()`);
    await waitForExpression(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    expect(await view.evaluate(`(async () => {
      const {IndexedDbPersistenceBackend} = await import('/src/browser-persistence/backend.ts');
      return await new IndexedDbPersistenceBackend(indexedDB).load();
    })()`)).toBeNull();
    await view.navigate(origin + "/");
    await waitForExpression(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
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
    await waitForExpression(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    await view.navigate(origin + "/");
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '=4+5'`, "true");
    await view.evaluate(`document.querySelector('button[aria-label="Add sheet"]').click()`);
    await waitForExpression(view, `document.querySelectorAll('[role="tab"]').length === 2`, "true");
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', '17');
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));
    })()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '17' && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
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
    await waitForExpression(view, `Array.from(document.querySelectorAll('[role="tab"]')).some(tab => tab.textContent === 'Budget') && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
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
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Undo').click()`);
    await waitForExpression(view, `document.querySelectorAll('[role="tab"]').length === 2`, "true");
    await view.evaluate(`(() => {
      Array.from(document.querySelectorAll('[role="tab"]')).find(tab => tab.textContent === 'Budget').click();
    })()`);
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Sheet actions').click()`);
    await view.evaluate(`Array.from(document.querySelectorAll('[role="menuitem"]')).find(button => button.textContent === 'Move or copy…').click()`);
    await waitForExpression(view, `document.querySelector('[role="dialog"]')?.getAttribute('aria-label') === 'Move or Copy'`, "true");
    await view.evaluate(`(() => {const select = document.querySelector('select[aria-label="Position"]'); select.value = 'sheet-1'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await Bun.write(new URL('../../../../.tmp/workbook-move-copy-dialog-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.evaluate(`document.querySelector('[role="dialog"]').requestSubmit()`);
    await waitForExpression(view, `document.querySelector('[role="tab"]')?.textContent === 'Budget'`, "true");
    await view.evaluate(`document.querySelector('button[aria-label="Bold (Ctrl+B)"]').click()`);
    await waitForExpression(view, `document.querySelector('button[aria-label="Bold (Ctrl+B)"]')?.getAttribute('aria-pressed') === 'true'`, "true");
    await view.evaluate(`document.querySelector('button[aria-label="Align Center"]').click()`);
    await waitForExpression(view, `document.querySelector('button[aria-label="Align Center"]')?.getAttribute('aria-pressed') === 'true' && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    await view.evaluate(`(() => {const select = document.querySelector('select[aria-label="Borders"]'); select.value = 'outer'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await waitForExpression(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    await view.evaluate(`document.querySelector('[data-testid="workbook-grid"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'ArrowDown', bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === ''`, "true");
    await view.evaluate(`(() => {
      const details = document.querySelector('[data-testid="workbook-border-style-controls"]'); details.open = true;
      const stroke = details.querySelector('select'); stroke.value = 'double'; stroke.dispatchEvent(new Event('change', {bubbles: true}));
      const input = details.querySelector('input'); Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, '#ff0000');
      input.dispatchEvent(new Event('input', {bubbles: true}));
    })()`);
    await view.evaluate(`document.querySelector('[data-testid="workbook-border-style-controls"] form').requestSubmit()`);
    await Bun.write(new URL('../../../../.tmp/workbook-border-style-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.evaluate(`(() => {
      document.querySelector('[data-testid="workbook-border-style-controls"]').open = false;
      const select = document.querySelector('select[aria-label="Borders"]'); select.value = 'outer'; select.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
    await waitForExpression(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    await view.evaluate(`document.querySelector('[data-testid="workbook-grid"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'ArrowDown', bubbles: true, cancelable: true}))`);
    await view.evaluate(`(() => {
      const details = document.querySelector('[data-testid="workbook-font-color-controls"]'); details.open = true;
      const input = details.querySelector('input[aria-label="Background color"]'); Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, '#ffff00');
      input.dispatchEvent(new Event('input', {bubbles: true}));
    })()`);
    await view.evaluate(`document.querySelector('input[aria-label="Background color"]').closest('form').requestSubmit()`);
    await waitForExpression(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-font-color-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.evaluate(`document.querySelector('[data-testid="workbook-font-color-controls"]').open = false`);
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', '1\\t2');
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));
    })()`);
    await waitForExpression(view, `Array.from(document.querySelectorAll('button')).some(button => button.textContent === 'Merge cells' && !button.disabled)`, "true");
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Merge cells').click()`);
    await waitForExpression(view, `document.querySelector('[role="dialog"]')?.getAttribute('aria-label') === 'Merge cells'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-merge-confirmation-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.evaluate(`Array.from(document.querySelector('[role="dialog"]').querySelectorAll('button')).find(button => button.textContent === 'Merge and discard contents').click()`);
    await waitForExpression(view, `!document.querySelector('[role="dialog"]') && Array.from(document.querySelectorAll('button')).some(button => button.textContent === 'Split merged cells in selection')`, "true");
    await view.evaluate(`(() => {const select = document.querySelector('select[aria-label="Freeze panes"]'); select.value = 'freeze-top-row'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await waitForExpression(view, `!document.querySelector('select[aria-label="Freeze panes"]').disabled && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    await view.evaluate(`Array.from(document.querySelectorAll('label')).find(label => label.textContent === 'Gridlines').querySelector('input').click()`);
    await waitForExpression(view, `Array.from(document.querySelectorAll('label')).find(label => label.textContent === 'Gridlines').querySelector('input').checked === false && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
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
    await view.evaluate(`(() => {const select = document.querySelector('select[aria-label="Clear options"]'); select.value = 'content'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === ''`, "true");
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Undo').click()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Name'`, "true");
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Create filter').click()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-table-filter-3"]') && !!document.querySelector('[data-testid="workbook-table-filter-4"]')`, "true");
    await view.evaluate(`document.querySelector('[data-testid="workbook-table-filter-3"]').click()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-table-filter-menu"]')`, "true");
    await view.evaluate(`document.querySelector('[data-testid="workbook-table-filter-auto-apply"]').click()`);
    await view.evaluate(`document.querySelector('[data-testid="workbook-table-filter-value-0"] input').click()`);
    await Bun.write(new URL('../../../../.tmp/workbook-value-filter-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.evaluate(`document.querySelector('[data-testid="workbook-table-filter-apply"]').click()`);
    await waitForExpression(view, `!document.querySelector('[data-testid="workbook-table-filter-menu"]') && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-persistence-browser.png', import.meta.url), await view.screenshot({format: "png"}));
  } catch (error) {await captureFailure(view, "workbook-persistence"); throw error;}
}, 30_000);
