import {test} from "bun:test";
import {origin, waitForExpression, ensureWebviewTmpDir, captureFailure} from "./harness";
import {runMenuCommand} from "./workbook-test-controls";
test("replacement validation shows rejection and accepted-warning feedback", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  const click = (text: string) => view.evaluate(`Array.from((document.querySelector('[role=dialog]') ?? document).querySelectorAll('button')).find(button => button.textContent.trim() === ${JSON.stringify(text)}).click()`);
  const paste = (text: string) => view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus(); const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', ${JSON.stringify(text)}); grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));})()`);
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await runMenuCommand(view, "data-validation");
    await waitForExpression(view, `!!document.querySelector('[data-testid="data-validation-values-input"]')`, "true");
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="data-validation-values-input"]'); Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value').set.call(input, 'Allowed'); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
    await click("Apply"); await waitForExpression(view, `!document.querySelector('[role=dialog]')`, "true");
    await paste("Wrong");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-validation-feedback"]')?.textContent.includes('Choose one of: Allowed') && document.querySelector('textarea[aria-label="Formula bar"]')?.value === ''`, "true");
    await view.click('[data-testid="workbook-validation-feedback"] button');
    await runMenuCommand(view, "data-validation");
    await waitForExpression(view, `!!document.querySelector('[data-testid="data-validation-invalid-behavior"]')`, "true");
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="data-validation-invalid-behavior"]'); Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value').set.call(input, 'warn'); input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await click("Apply"); await waitForExpression(view, `!document.querySelector('[role=dialog]')`, "true");
    await paste("Wrong");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-validation-feedback"]')?.textContent.includes('This value is not in the allowed list: Allowed') && document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Wrong'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-validation-feedback-browser.png', import.meta.url), await view.screenshot({format: "png"}));
  } catch (error) {await captureFailure(view, "workbook-validation-feedback"); throw error;}
}, 30_000);
