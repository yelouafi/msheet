import {test} from "bun:test";
import {origin, waitForExpression, ensureWebviewTmpDir, captureFailure} from "./harness";
import {runMenuCommand} from "./workbook-test-controls";
test("replacement validation shows rejection and accepted-warning feedback", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  const panel = `document.querySelector('[role=complementary][aria-label="Data validation"]')`;
  const save = async () => {
    await view.evaluate(`Array.from(${panel}.querySelectorAll('button')).find(button => button.textContent.trim() === 'Save').click()`);
    await waitForExpression(view, `Array.from(${panel}.querySelectorAll('button')).find(button => button.textContent.trim() === 'Save').disabled`, "true");
  };
  const setValue = (testId: string, prototype: string, value: string, event: "input" | "change") => view.evaluate(`(() => {const input = document.querySelector('[data-testid="${testId}"]'); Object.getOwnPropertyDescriptor(${prototype}.prototype, 'value').set.call(input, ${JSON.stringify(value)}); input.dispatchEvent(new Event('${event}', {bubbles: true}));})()`);
  const paste = (text: string) => view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus(); const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', ${JSON.stringify(text)}); grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));})()`);
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await runMenuCommand(view, "data-validation");
    await waitForExpression(view, `!!document.querySelector('[data-testid="data-validation-source-kind"]')`, "true");
    await setValue("data-validation-source-kind", "HTMLSelectElement", "literal", "change");
    await waitForExpression(view, `!!document.querySelector('[data-testid="data-validation-values-input"]')`, "true");
    await setValue("data-validation-values-input", "HTMLTextAreaElement", "Allowed", "input");
    await save();
    await paste("Wrong");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-validation-feedback"]')?.textContent.includes('Choose one of: Allowed') && document.querySelector('textarea[aria-label="Formula bar"]')?.value === ''`, "true");
    await view.click('[data-testid="workbook-validation-feedback"] button');
    await runMenuCommand(view, "data-validation");
    await waitForExpression(view, `document.querySelector('[data-testid="data-validation-source-kind"]')?.value === 'literal'`, "true");
    await view.click('[data-testid="data-validation-more-options"] [data-panel-section-toggle]');
    await waitForExpression(view, `!!document.querySelector('[data-testid="data-validation-invalid-behavior"]')`, "true");
    await setValue("data-validation-invalid-behavior", "HTMLSelectElement", "warn", "change");
    await save();
    await paste("Wrong");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-validation-feedback"]')?.textContent.includes('This value is not in the allowed list: Allowed') && document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Wrong'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-validation-feedback-browser.png', import.meta.url), await view.screenshot({format: "png"}));
  } catch (error) {await captureFailure(view, "workbook-validation-feedback"); throw error;}
}, 30_000);
