import {test} from "bun:test";
import {clickWorkbookButton} from "./workbook-test-controls";
import {origin, waitForExpression, ensureWebviewTmpDir, captureFailure} from "./harness";
test("replacement conditional-format panel creates and manages persisted rules", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  const panel = '[data-testid="workbook-conditional-format-panel"]';
  const click = async (text: string, inPanel = true) => {
    if (!inPanel) {await clickWorkbookButton(view, text); return;}
    await view.evaluate(`Array.from(${inPanel ? "document.querySelector(" + JSON.stringify(panel) + ")" : "document"}.querySelectorAll('button')).find(button => button.textContent.trim() === ${JSON.stringify(text)}).click()`);
  };
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus(); const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', '8'); grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));})()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '8'`, "true");
    await click("Conditional formatting", false);
    await waitForExpression(view, `!!document.querySelector(${JSON.stringify(panel + " [role=complementary]")})`, "true");
    await click("New rule");
    await waitForExpression(view, `!!document.querySelector(${JSON.stringify(panel + ' input[aria-label="Threshold"]')})`, "true");
    await view.evaluate(`(() => {const root = document.querySelector(${JSON.stringify(panel)}); const input = root.querySelector('input[aria-label="Threshold"]'); Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, '5'); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
    await click("Add rule");
    await waitForExpression(view, `document.querySelectorAll(${JSON.stringify(panel + ' button[aria-label^="Edit rule"]')}).length === 1 && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.click(panel + ' button[aria-label^="Duplicate rule"]');
    await waitForExpression(view, `document.querySelectorAll(${JSON.stringify(panel + ' button[aria-label^="Edit rule"]')}).length === 2 && !document.querySelector(${JSON.stringify(panel + ' fieldset')}).disabled`, "true");
    await view.click(panel + ' button[aria-label^="Delete rule"]');
    await waitForExpression(view, `document.querySelectorAll(${JSON.stringify(panel + ' button[aria-label^="Edit rule"]')}).length === 1`, "true");
    await click("Undo", false);
    await waitForExpression(view, `document.querySelectorAll(${JSON.stringify(panel + ' button[aria-label^="Edit rule"]')}).length === 2 && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-conditional-format-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await click("Conditional formatting", false);
    await waitForExpression(view, `document.querySelectorAll(${JSON.stringify(panel + ' button[aria-label^="Edit rule"]')}).length === 2`, "true");
    await view.click(panel + ' button[aria-label="Close inspector"]');
    await waitForExpression(view, `!document.querySelector(${JSON.stringify(panel)}) && document.activeElement === document.querySelector('[data-testid="workbook-grid"]')`, "true");
  } catch (error) {await captureFailure(view, "workbook-conditional-format"); throw error;}
}, 30_000);
