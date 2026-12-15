import {expect, test} from "bun:test";
import {origin, waitForExpression, ensureWebviewTmpDir, captureFailure} from "./harness";
import {runMenuCommand} from "./workbook-test-controls";

test("named-range panel creates and renames names with history and reload", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1200, height: 850, dataStore: "ephemeral"});
  const fill = async (selector: string, value: string) => view.evaluate(`(() => {
    const input = document.querySelector(${JSON.stringify(selector)}); input.focus();
    Object.getOwnPropertyDescriptor(input instanceof HTMLTextAreaElement ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(value)});
    input.dispatchEvent(new Event('input', {bubbles: true}));
  })()`);
  const click = async (selector: string) => view.evaluate(`document.querySelector(${JSON.stringify(selector)}).click()`);
  const idle = async () => waitForExpression(view, `document.querySelector('[data-testid="named-range-panel-form"] fieldset')?.disabled`, "false");
  const opened = async () => waitForExpression(view, `!!document.querySelector('[data-testid="workbook-named-range-panel"] [data-testid="named-range-name"]')`, "true");
  const goTo = async (reference: string) => {
    await fill('[data-testid="workbook-formula-bar"] input', reference);
    await view.evaluate(`document.querySelector('[data-testid="workbook-formula-bar"] input').dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
  };
  const formula = `document.querySelector('textarea[aria-label="Formula bar"]')?.value`;
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', '4\\t=Amount*2');
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));})()`);
    await waitForExpression(view, formula, "4");
    await runMenuCommand(view, "named-range-manager"); await opened();
    await fill('[data-testid="named-range-name"]', "Amount");
    await fill('[data-testid="named-range-reference"]', "='Sheet1'!$A$1");
    await click('[data-testid="named-range-save"]'); await idle();
    await waitForExpression(view, `document.querySelectorAll('[data-testid="named-range-row"]').length`, "1");
    await fill('[data-testid="named-range-name"]', "Price");
    await fill('[data-testid="named-range-comment"]', "Unit price");
    await click('[data-testid="named-range-save"]'); await idle();
    await waitForExpression(view, `document.querySelector('[data-testid="named-range-row"]')?.textContent.includes('Price')`, "true");
    expect(await view.evaluate(`document.querySelector('[role="alert"]') === null`)).toBe(true);
    await captureFailure(view, "workbook-named-ranges");
    await click('[data-testid="named-range-cancel"]');
    await goTo("B1"); await waitForExpression(view, formula, "=Price*2");
    for (const redo of [false, true]) {
      await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
        grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'z', ctrlKey: true, shiftKey: ${redo}, bubbles: true, cancelable: true}));})()`);
      await waitForExpression(view, `document.querySelector('[data-testid="workbook-formula-bar"] input')?.value`, "A1:B1");
      await goTo("B1"); await waitForExpression(view, formula, redo ? "=Price*2" : "=Amount*2");
    }
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await goTo("B1"); await waitForExpression(view, formula, "=Price*2");
    await runMenuCommand(view, "named-range-manager"); await opened();
    await waitForExpression(view, `document.querySelector('[data-testid="named-range-comment"]')?.value`, "Unit price");
    await click('[data-testid="named-range-new"]');
    await fill('[data-testid="named-range-name"]', "LocalArea");
    await fill('[data-testid="named-range-reference"]', "='Sheet1'!$C$3:$D$4");
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="named-range-scope"]');
      input.value = 'worksheet:sheet-1'; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await click('[data-testid="named-range-save"]'); await idle();
    await waitForExpression(view, `document.querySelectorAll('[data-testid="named-range-row"]').length`, "2");
    expect(await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="named-range-row"]')).find(row => row.children[0].textContent === 'LocalArea').children[2].textContent.trim()`)).toBe("Sheet1");
    await click('[data-testid="named-range-navigate"]');
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-formula-bar"] input')?.value`, "LocalArea");
    await runMenuCommand(view, "named-range-manager"); await opened();
    await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="workbook-named-range-panel"] button')).find(button => button.textContent.trim() === 'Delete').click()`);
    await waitForExpression(view, `document.querySelectorAll('[data-testid="named-range-row"]').length`, "1");
    await idle();
    await waitForExpression(view, `document.querySelector('[data-testid="named-range-name"]')?.value`, "Price");
    await click('[data-testid="named-range-cancel"]');
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
  } catch (error) {await captureFailure(view, "workbook-named-ranges-failure"); throw error;}
}, 30000);
