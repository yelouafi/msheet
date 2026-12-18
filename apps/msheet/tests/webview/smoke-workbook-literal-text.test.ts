import {test} from "bun:test";
import {origin, waitForExpression, ensureWebviewTmpDir, captureFailure} from "./harness";
test("replacement literal text survives reopening the cell editor and persisted reload", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1100, height: 750, dataStore: "ephemeral"});
  const formula = 'textarea[aria-label="Formula bar"]', editor = 'textarea[aria-label="Cell editor"]';
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus(); const clipboardData = new DataTransfer();
      clipboardData.setData('text/plain', "'=North"); grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));})()`);
    await waitForExpression(view, `document.querySelector(${JSON.stringify(formula)})?.value`, "'=North");
    await view.evaluate(`document.querySelector('[data-testid="workbook-grid"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'F2', bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `document.querySelector(${JSON.stringify(editor)})?.value`, "'=North");
    await view.evaluate(`document.querySelector(${JSON.stringify(editor)}).dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `!!document.querySelector(${JSON.stringify(editor)})`, "false");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState`, "saved");
    await view.navigate(origin + "/");
    // Reload restores the local working position: Enter left the active cell on A2.
    await waitForExpression(view, `document.querySelector('[data-testid="active-cell-label"]')?.value`, "A2");
    await view.evaluate(`document.querySelector('[data-testid="workbook-grid"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'ArrowUp', bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `document.querySelector(${JSON.stringify(formula)})?.value`, "'=North");
    await captureFailure(view, "workbook-literal-text");
  } catch (error) {await captureFailure(view, "workbook-literal-text-failure"); throw error;}
}, 45_000);
