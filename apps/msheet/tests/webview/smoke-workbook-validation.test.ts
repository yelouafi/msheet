import {test} from "bun:test";
import {origin, waitForExpression, ensureWebviewTmpDir, captureFailure} from "./harness";
import {runMenuCommand} from "./workbook-test-controls";
test("replacement validation panel persists rules and restores clearing through undo", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  const panel = `document.querySelector('[role=complementary][aria-label="Data validation"]')`;
  const click = async (text: string) => {
    await view.evaluate(`Array.from((${panel} ?? document).querySelectorAll('button')).concat(Array.from(document.querySelectorAll('button'))).find(button => button.textContent.trim() === ${JSON.stringify(text)} || button.getAttribute('aria-label') === ${JSON.stringify(text)}).click()`);
  };
  const setValue = async (testId: string, prototype: string, value: string, event: "input" | "change") => {
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="${testId}"]'); Object.getOwnPropertyDescriptor(${prototype}.prototype, 'value').set.call(input, ${JSON.stringify(value)}); input.dispatchEvent(new Event('${event}', {bubbles: true}));})()`);
  };
  const open = async () => {
    await runMenuCommand(view, "data-validation");
    await waitForExpression(view, `!!document.querySelector('[data-testid="data-validation-source-kind"]')`, "true");
  };
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await open();
    await waitForExpression(view, `document.querySelector('[data-testid="data-validation-source-kind"]').value === 'any'`, "true");
    await setValue("data-validation-source-kind", "HTMLSelectElement", "literal", "change");
    await waitForExpression(view, `!!document.querySelector('[data-testid="data-validation-values-input"]')`, "true");
    await setValue("data-validation-values-input", "HTMLTextAreaElement", "Red\nBlue", "input");
    await click("Save");
    await waitForExpression(view, `!!${panel} && document.activeElement === document.querySelector('[data-testid="workbook-grid"]') && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.click('[data-testid="workbook-validation-dropdown"]');
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-validation-menu"]')`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-validation-menu-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.evaluate(`Array.from(document.querySelectorAll('[role="menuitemradio"]')).find(button => button.textContent.trim() === 'Blue').click()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Blue' && !document.querySelector('[data-testid="workbook-validation-menu"]') && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await open();
    await waitForExpression(view, `document.querySelector('[data-testid="data-validation-values-input"]')?.value === 'Red\\nBlue'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-validation-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    // "Any value" saved clears the target.
    await setValue("data-validation-source-kind", "HTMLSelectElement", "any", "change");
    await click("Save");
    await waitForExpression(view, `!document.querySelector('[data-testid="workbook-validation-dropdown"]') && document.querySelector('[data-testid="data-validation-source-kind"]')?.value === 'any'`, "true");
    await click("Undo");
    await open();
    await waitForExpression(view, `document.querySelector('[data-testid="data-validation-values-input"]')?.value === 'Red\\nBlue'`, "true");
    await click("Cancel");
    await waitForExpression(view, `!${panel} && document.activeElement === document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await view.evaluate(`document.querySelector('[data-testid="workbook-grid"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'Delete', bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === ''`, "true");
    await open();
    await setValue("data-validation-source-kind", "HTMLSelectElement", "checkbox", "change");
    await waitForExpression(view, `!document.querySelector('[data-testid="data-validation-values-input"]')`, "true");
    await view.click('[data-testid="data-validation-more-options"] [data-panel-section-toggle]');
    await waitForExpression(view, `!!document.querySelector('[data-testid="data-validation-input-message"]')`, "true");
    await setValue("data-validation-input-message", "HTMLInputElement", "Confirm using the checkbox", "input");
    await click("Save");
    await waitForExpression(view, `!!document.querySelector('[data-testid="data-validation-checkbox-0-0"]')`, "true");
    await view.click('[data-testid="data-validation-checkbox-0-0"]');
    await waitForExpression(view, `document.querySelector('[data-testid="data-validation-checkbox-0-0"]')?.getAttribute('aria-checked') === 'true' && document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'TRUE'`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-validation-input-help"]')?.textContent === 'Confirm using the checkbox' && !document.querySelector('[data-testid="workbook-validation-dropdown"]')`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-validation-help-browser.png', import.meta.url), await view.screenshot({format: "png"}));
  } catch (error) {await captureFailure(view, "workbook-validation"); throw error;}
}, 30_000);
