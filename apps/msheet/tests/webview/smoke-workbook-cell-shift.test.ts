import { expect, test } from "bun:test";
import { origin, waitForExpression, ensureWebviewTmpDir, captureFailure } from "./harness";
import { runMenuCommand } from "./workbook-test-controls";

test("replacement cell controls shift all four directions with formulas, history, focus and persistence", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1200, height: 850, dataStore: "ephemeral"});
  const formula = `document.querySelector('textarea[aria-label="Formula bar"]')?.value`;
  const goTo = async (reference: string) => {
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="workbook-formula-bar"] input'); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(reference)});
      input.dispatchEvent(new Event('input', {bubbles: true}));
      input.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}));})()`);
  };
  const shift = async (operation: string) => {
    // Cell shifts are menu commands: Insert > Cells and Edit > Delete (the menu waits for the availability check).
    const commandId = {"insert-row": "insert-cells-shift-down", "insert-column": "insert-cells-shift-right",
      "delete-row": "delete-cells-shift-up", "delete-column": "delete-cells-shift-left"}[operation]!;
    await runMenuCommand(view, commandId);
    await waitForExpression(view, `document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
  };
  const history = async (redo: boolean) => {
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'z', ctrlKey: true, shiftKey: ${redo}, bubbles: true, cancelable: true}));})()`);
  };
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', '3\\t=A1*2');
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));})()`);
    await waitForExpression(view, formula, "3");
    await goTo("A1"); await shift("insert-row");
    await goTo("B1"); await waitForExpression(view, formula, "=A2*2");
    await history(false); await goTo("B1"); await waitForExpression(view, formula, "=A1*2");
    await history(true); await goTo("B1"); await waitForExpression(view, formula, "=A2*2");
    await goTo("A2"); await shift("insert-column");
    await goTo("B1"); await waitForExpression(view, formula, "=B2*2");
    await goTo("A2"); await shift("delete-column");
    await goTo("B1"); await waitForExpression(view, formula, "=A2*2");
    await goTo("A1"); await shift("delete-row");
    await goTo("B1"); await waitForExpression(view, formula, "=A1*2");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    expect(await view.evaluate(`document.querySelector('[role="alert"]') === null`)).toBe(true);
    await captureFailure(view, "workbook-cell-shifts");
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await goTo("B1"); await waitForExpression(view, formula, "=A1*2");
  } catch (error) {await captureFailure(view, "workbook-cell-shifts-failure"); throw error;}
}, 30000);
