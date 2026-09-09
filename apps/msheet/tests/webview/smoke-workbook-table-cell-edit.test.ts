import {test} from "bun:test";
import {origin, waitForExpression, ensureWebviewTmpDir, captureFailure} from "./harness";

test("replacement ordinary editing infers table formulas and grows rows through undo and reload", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1000, height: 720, dataStore: "ephemeral"});
  const nameBox = '[data-testid="workbook-formula-bar"] input';
  const formulaBar = 'textarea[aria-label="Formula bar"]';
  const fill = async (selector: string, value: string) => view.evaluate(`(() => {
    const input = document.querySelector(${JSON.stringify(selector)}); input.focus();
    Object.getOwnPropertyDescriptor(input instanceof HTMLTextAreaElement ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(value)});
    input.dispatchEvent(new Event('input', {bubbles: true}));
  })()`);
  const enter = async (selector: string) => view.evaluate(`document.querySelector(${JSON.stringify(selector)}).dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
  const goTo = async (cell: string) => {
    await fill(nameBox, cell); await enter(nameBox);
    await waitForExpression(view, `document.querySelector(${JSON.stringify(nameBox)})?.value`, cell);
  };
  const edit = async (cell: string, input: string) => {
    await goTo(cell); await fill(formulaBar, input); await enter(formulaBar);
    await waitForExpression(view, `!document.querySelector('[data-testid="workbook-formula-bar"] button[aria-label="Accept edit"]') && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
  };
  const expectInput = async (cell: string, input: string) => {
    await goTo(cell); await waitForExpression(view, `document.querySelector(${JSON.stringify(formulaBar)})?.value`, input);
  };
  try {
    await view.navigate(origin + "/?workbookRuntime=1");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', 'Item\\tDerived\\n2\\t\\n3\\t');
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));})()`);
    await waitForExpression(view, `document.querySelector(${JSON.stringify(formulaBar)})?.value`, "Item");
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Create table').click()`);
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-create-table-range"]')?.value`, "=$A$1:$B$3");
    await view.evaluate(`document.querySelector('[role="dialog"] button[type="submit"]').click()`);
    await waitForExpression(view, `document.querySelectorAll('button[data-testid^="workbook-table-filter-"]').length`, "2");
    await edit("B3", "=A3*2");
    await expectInput("B2", "=A2*2");
    await edit("A4", "4");
    await expectInput("B4", "=A4*2");
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Undo').click()`);
    await expectInput("A4", ""); await expectInput("B4", "");
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Redo').click()`);
    await expectInput("A4", "4"); await expectInput("B4", "=A4*2");
    await waitForExpression(view, `document.querySelector('[role="status"]')?.textContent`, "Saved locally");
    await view.navigate(origin + "/?workbookRuntime=1");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await edit("A5", "5"); await expectInput("B5", "=A5*2");
    await goTo("A6");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', '6\\t=A6*2\\n7\\t=A7*3');
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));})()`);
    await expectInput("B2", "=A2*3"); await expectInput("B6", "=A6*3"); await expectInput("B7", "=A7*3");
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Replace').click()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="find-query-input"]')`, "true");
    await fill('[data-testid="find-query-input"]', "~*3");
    await fill('[data-testid="find-replacement-input"]', "*4");
    await view.evaluate(`Array.from(document.querySelector('[role="dialog"]').querySelectorAll('button')).find(button => button.textContent === 'Replace All').click()`);
    await waitForExpression(view, `document.querySelector(${JSON.stringify(formulaBar)})?.value`, "=A7*4");
    await view.evaluate(`document.activeElement.dispatchEvent(new KeyboardEvent('keydown', {key: 'Escape', bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `!document.querySelector('[role="dialog"]')`, "true");
    await edit("A8", "8"); await expectInput("B8", "=A8*4");
    await fill(nameBox, "A7:B8"); await enter(nameBox);
    await waitForExpression(view, `document.querySelector(${JSON.stringify(formulaBar)})?.value`, "7");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const clipboardData = new DataTransfer();
      grid.dispatchEvent(new ClipboardEvent('copy', {bubbles: true, cancelable: true, clipboardData}));
      globalThis.__tableCopiedData = clipboardData;
    })()`);
    await goTo("A9");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: globalThis.__tableCopiedData}));})()`);
    await expectInput("B9", "=A9*4"); await expectInput("B10", "=A10*4");
    await edit("A11", "11"); await expectInput("B11", "=A11*4");
    await captureFailure(view, "workbook-table-cell-edit");
  } catch (error) {await captureFailure(view, "workbook-table-cell-edit-failure"); throw error;}
}, 30_000);
