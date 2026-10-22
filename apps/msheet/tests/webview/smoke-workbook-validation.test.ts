import {test} from "bun:test";
import {origin, waitForExpression, ensureWebviewTmpDir, captureFailure} from "./harness";
import {runMenuCommand} from "./workbook-test-controls";
test("replacement validation dialog persists rules and restores clearing through undo", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  const click = async (text: string) => {
    await view.evaluate(`Array.from((document.querySelector('[role=dialog]') ?? document).querySelectorAll('button')).find(button => button.textContent.trim() === ${JSON.stringify(text)} || button.getAttribute('aria-label') === ${JSON.stringify(text)}).click()`);
  };
  const open = async () => {
    await runMenuCommand(view, "data-validation");
    await waitForExpression(view, `!!document.querySelector('[data-testid="data-validation-values-input"]')`, "true");
  };
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await open();
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="data-validation-values-input"]'); Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value').set.call(input, 'Red\\nBlue'); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
    await click("Apply");
    await waitForExpression(view, `!document.querySelector('[role=dialog]') && document.activeElement === document.querySelector('[data-testid="workbook-grid"]') && document.querySelector('[role=status]')?.textContent === 'Saved locally'`, "true");
    await view.click('[data-testid="workbook-validation-dropdown"]');
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-validation-menu"]')`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-validation-menu-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.evaluate(`Array.from(document.querySelectorAll('[role="menuitemradio"]')).find(button => button.textContent.trim() === 'Blue').click()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Blue' && !document.querySelector('[data-testid="workbook-validation-menu"]') && document.querySelector('[role=status]')?.textContent === 'Saved locally'`, "true");
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await open();
    await waitForExpression(view, `document.querySelector('[data-testid="data-validation-values-input"]').value === 'Red\\nBlue'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-validation-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await click("Clear validation");
    await waitForExpression(view, `!document.querySelector('[role=dialog]')`, "true");
    await click("Undo");
    await open();
    await waitForExpression(view, `document.querySelector('[data-testid="data-validation-values-input"]').value === 'Red\\nBlue'`, "true");
    await click("Cancel");
    await waitForExpression(view, `!document.querySelector('[role=dialog]') && document.activeElement === document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await view.evaluate(`document.querySelector('[data-testid="workbook-grid"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'Delete', bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === ''`, "true");
    await open();
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="data-validation-source-kind"]'); Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value').set.call(input, 'checkbox'); input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await waitForExpression(view, `!document.querySelector('[data-testid="data-validation-values-input"]')`, "true");
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="data-validation-input-message"]'); Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'Confirm using the checkbox'); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
    await click("Apply");
    await waitForExpression(view, `!document.querySelector('[role=dialog]') && !!document.querySelector('[data-testid="data-validation-checkbox-0-0"]')`, "true");
    await view.click('[data-testid="data-validation-checkbox-0-0"]');
    await waitForExpression(view, `document.querySelector('[data-testid="data-validation-checkbox-0-0"]')?.getAttribute('aria-checked') === 'true' && document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'TRUE'`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-validation-input-help"]')?.textContent === 'Confirm using the checkbox' && !document.querySelector('[data-testid="workbook-validation-dropdown"]')`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-validation-help-browser.png', import.meta.url), await view.screenshot({format: "png"}));
  } catch (error) {await captureFailure(view, "workbook-validation"); throw error;}
}, 30_000);
