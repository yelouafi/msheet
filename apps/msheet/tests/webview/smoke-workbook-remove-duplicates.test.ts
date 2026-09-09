import {test} from "bun:test";
import {origin, waitForExpression, ensureWebviewTmpDir, captureFailure} from "./harness";

test("replacement duplicate dialog selects keys and persists compaction through undo redo and reload", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1100, height: 780, dataStore: "ephemeral"});
  const nameBox = '[data-testid="workbook-formula-bar"] input', formulaBar = 'textarea[aria-label="Formula bar"]';
  const fill = async (selector: string, value: string) => view.evaluate(`(() => {
    const input = document.querySelector(${JSON.stringify(selector)}); input.focus();
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(value)});
    input.dispatchEvent(new Event('input', {bubbles: true}));
  })()`);
  const goTo = async (cell: string) => {
    await fill(nameBox, cell);
    await view.evaluate(`document.querySelector(${JSON.stringify(nameBox)}).dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `document.querySelector(${JSON.stringify(nameBox)})?.value`, cell);
  };
  const expectInput = async (cell: string, input: string) => {
    await goTo(cell); await waitForExpression(view, `document.querySelector(${JSON.stringify(formulaBar)})?.value`, input);
  };
  try {
    await view.navigate(origin + "/?workbookRuntime=1");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await goTo("A1");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', ${JSON.stringify('Name\tQty\nTea\t2\ntea\t3\nCoffee\t4')});
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));})()`);
    await expectInput("A4", "Coffee"); await goTo("A1");
    await view.evaluate(`document.querySelector('[data-testid="workbook-remove-duplicates"]').click()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-remove-duplicates-dialog"]')`, "true");
    await view.evaluate(`Array.from(document.querySelector('[role="dialog"]').querySelectorAll('label')).find(label => label.textContent.trim() === 'Qty').querySelector('input').click()`);
    await captureFailure(view, "workbook-remove-duplicates");
    await view.evaluate(`Array.from(document.querySelector('[role="dialog"]').querySelectorAll('button')).find(button => button.textContent === 'OK').click()`);
    await waitForExpression(view, `document.querySelector('[role="dialog"] [role="status"]')?.textContent`, "Duplicate rows removed: 1. Unique rows remaining: 2.");
    await view.evaluate(`Array.from(document.querySelector('[role="dialog"]').querySelectorAll('button')).find(button => button.textContent === 'OK').click()`);
    await waitForExpression(view, `document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
    await expectInput("A3", "Coffee"); await expectInput("A4", "");
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Undo').click()`);
    await expectInput("A3", "tea"); await expectInput("A4", "Coffee");
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Redo').click()`);
    await expectInput("A3", "Coffee");
    await waitForExpression(view, `document.querySelector('[role="status"]')?.textContent`, "Saved locally");
    await view.navigate(origin + "/?workbookRuntime=1");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await expectInput("A3", "Coffee"); await expectInput("A4", "");
  } catch (error) {await captureFailure(view, "workbook-remove-duplicates-failure"); throw error;}
}, 45_000);
