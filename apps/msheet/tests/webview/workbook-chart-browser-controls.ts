import {expect} from "bun:test";
import {openWorkbookBrowser} from "./workbook-browser";
import {clickButtonOrMenuCommand, runMenuCommand} from "./workbook-test-controls";
type Browser = Awaited<ReturnType<typeof openWorkbookBrowser>>;

export function createChartBrowserControls(view: Bun.WebView, ui: Browser) {
  const ref = (row: number, col: number) => {
    let letters = ""; for (let n = col + 1; n; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + (n - 1) % 26) + letters;
    return `${letters}${row + 1}`;
  };
  const clickButtonByLabel = async (_view: Bun.WebView, label: string) => {
    if (await clickButtonOrMenuCommand(view, label)) return;
    await view.evaluate(`(() => {const button = Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === ${JSON.stringify(label)} || button.textContent.trim() === ${JSON.stringify(label)});
      if (!button || button.disabled) throw Error('Missing enabled button ' + ${JSON.stringify(label)}); button.click();})()`);
  };
  const setSelection = async (_view: Bun.WebView, row: number, col: number, endRow = row, endCol = col) => ui.goTo(ref(row, col) + (row === endRow && col === endCol ? "" : ":" + ref(endRow, endCol)));
  const clickCell = setSelection;
  const setCellInput = async (_view: Bun.WebView, row: number, col: number, input: string) => {await ui.goTo(ref(row, col)); await ui.paste(input); await ui.value(input);};
  const pressKey = async (_view: Bun.WebView, key: string) => ui.key(key);
  // Evaluate the original DOM/native-document assertions against the actual
  // saved document. No application globals or alternate storage are installed.
  const waitForExpression = async (_view: Bun.WebView, expression: string, expected: string) => {
    try {await ui.wait(expression, expected);} catch (error) {throw Error(expression + "\n" + String(error));}
  };
  const assertSaved = async (_view: Bun.WebView, expression: string, expected: string) => {
    const saved = await ui.document();
    const actual = String(await view.evaluate(`((workbook) => (${expression}))(${JSON.stringify(saved)})`) ?? "");
    try {const a = JSON.parse(actual), e = JSON.parse(expected); expect(a).toEqual(e);}
    catch (error) {if (error instanceof SyntaxError) expect(actual).toBe(expected); else throw error;}
  };
  const visibility = async (axis: "row" | "column", operation: "hide" | "show", start: number, count: number) => {
    // Whole rows/columns come from the gesture (RC-S4g1): an axis reference, not a cell block that spans the grid.
    // The name box then shows the full block (A2:Z4, B1:B100), so ui.goTo's echo check does not apply.
    const letters = (col: number) => ref(0, col).slice(0, -1), first = letters(start), last = letters(start + count - 1);
    const reference = axis === "row" ? `${start + 1}:${start + count}` : `${first}:${last}`;
    const label = axis === "row" ? `^A${start + 1}:[A-Z]+${start + count}$` : `^${first}1:${last}[0-9]+$`;
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="active-cell-label"]'); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(reference)});
      input.dispatchEvent(new Event('input', {bubbles: true})); input.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}));})()`);
    await ui.wait(`String(new RegExp(${JSON.stringify(label)}).test(document.querySelector('[data-testid="active-cell-label"]')?.value ?? ''))`);
    // Format > Hide and unhide; runMenuCommand waits for the command to be enabled.
    await runMenuCommand(view, `${operation}-${axis === "row" ? "rows" : "columns"}`);
    await ui.saved();
  };
async function revealChartEditorControl(view: Bun.WebView, testId: string): Promise<void> {
  const changed = String(await view.evaluate(`(() => {
    const control = document.querySelector(${JSON.stringify(`[data-testid="${testId}"]`)});
    const panel = control?.closest('[data-chart-editor-tab-panel]');
    const tabId = panel?.getAttribute('data-chart-editor-tab-panel');
    const tab = tabId
      ? document.querySelector('[data-inspector-tab="' + tabId + '"]')
      : null;
    if (tab instanceof HTMLButtonElement && tab.getAttribute('aria-selected') !== 'true') {
      tab.click();
      return 'changed';
    }
    return 'ready';
  })()`));
  if (changed === "changed") await Bun.sleep(50);
}

async function clickByTestId(view: Bun.WebView, testId: string): Promise<void> {
  await revealChartEditorControl(view, testId);
  await view.evaluate(`document.querySelector(${JSON.stringify(`[data-testid="${testId}"]`)})?.scrollIntoView({ block: "center" })`);
  await Bun.sleep(50);
  await view.click(`[data-testid="${testId}"]`);
}

/** With `commit`, presses Enter afterwards: live panel fields commit on Enter or blur, not on each keystroke. */
async function setTextInputByTestId(
  view: Bun.WebView,
  testId: string,
  value: string,
  {commit = false}: {commit?: boolean} = {},
): Promise<void> {
  await revealChartEditorControl(view, testId);
  await view.evaluate(`(() => {
    const testId = ${JSON.stringify(testId)};
    const value = ${JSON.stringify(value)};
    const input = document.querySelector(\`[data-testid="\${testId}"]\`);
    if (!(input instanceof HTMLInputElement)) {
      throw new Error(\`Missing text input \${testId}\`);
    }

    input.focus();
    const descriptor = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, "value");
    descriptor?.set?.call(input, value);
    input.dispatchEvent(new Event("input", { bubbles: true }));
    if (${JSON.stringify(commit)}) input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true }));
  })()`);
}

/** Sets a slider as a drag would and releases it: sliders commit once on release. */
async function setRangeInputByTestId(
  view: Bun.WebView,
  testId: string,
  value: string,
): Promise<void> {
  await revealChartEditorControl(view, testId);
  await view.evaluate(`(() => {
    const testId = ${JSON.stringify(testId)};
    const value = ${JSON.stringify(value)};
    const input = document.querySelector(\`[data-testid="\${testId}"]\`);
    if (!(input instanceof HTMLInputElement) || input.type !== "range") {
      throw new Error(\`Missing range input \${testId}\`);
    }

    input.focus();
    const descriptor = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, "value");
    descriptor?.set?.call(input, value);
    input.dispatchEvent(new Event("input", { bubbles: true }));
    input.dispatchEvent(new PointerEvent("pointerup", { bubbles: true }));
  })()`);
}

async function setSelectValueByTestId(
  view: Bun.WebView,
  testId: string,
  value: string,
): Promise<void> {
  await revealChartEditorControl(view, testId);
  await view.evaluate(`(() => {
    const testId = ${JSON.stringify(testId)};
    const value = ${JSON.stringify(value)};
    const select = document.querySelector(\`[data-testid="\${testId}"]\`);
    if (!(select instanceof HTMLSelectElement)) {
      throw new Error(\`Missing select \${testId}\`);
    }

    select.value = value;
    select.dispatchEvent(new Event("change", { bubbles: true }));
  })()`);
}

async function clickCheckboxByTestId(
  view: Bun.WebView,
  testId: string,
): Promise<void> {
  await revealChartEditorControl(view, testId);
  await view.evaluate(`(() => {
    const testId = ${JSON.stringify(testId)};
    const input = document.querySelector(\`[data-testid="\${testId}"]\`);
    if (!(input instanceof HTMLInputElement) || input.type !== "checkbox") {
      throw new Error(\`Missing checkbox \${testId}\`);
    }

    input.click();
  })()`);
}

async function setColorInputByTestId(
  view: Bun.WebView,
  testId: string,
  value: string,
): Promise<void> {
  await view.evaluate(`(() => {
    const testId = ${JSON.stringify(testId)};
    const value = ${JSON.stringify(value)};
    const input = document.querySelector(\`[data-testid="\${testId}"]\`);
    if (!(input instanceof HTMLInputElement) || input.type !== "color") {
      throw new Error(\`Missing color input \${testId}\`);
    }

    const descriptor = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, "value");
    descriptor?.set?.call(input, value);
    input.dispatchEvent(new Event("input", { bubbles: true }));
    input.dispatchEvent(new Event("change", { bubbles: true }));
  })()`);
}
  const beginPointerDragSheetObjectThroughHitTarget = async (_view: Bun.WebView, testId: string,
    {deltaX = 0, deltaY = 0, offsetX = 12, offsetY = 12, previewTestId = testId} = {}) => {
    await view.evaluate(`(() => {const targetElement = document.querySelector('[data-testid="${testId}"]'), object = document.querySelector('[data-testid="${previewTestId}"]');
      const rect = targetElement.getBoundingClientRect(), preview = object.getBoundingClientRect();
      const clientX = Math.round(rect.left + ${offsetX}), clientY = Math.round(rect.top + ${offsetY}), target = document.elementFromPoint(clientX, clientY);
      if (!target || !target.closest('[data-testid="${testId}"]')) throw Error('Wrong chart drag hit target: ' + target?.outerHTML);
      const pointerInit = {bubbles: true, cancelable: true, button: 0, buttons: 1, pointerId: 9, pointerType: 'mouse', isPrimary: true, clientX, clientY};
      window.__msheetSheetObjectDrag = {pointerInit, clientX, clientY, deltaX: ${deltaX}, deltaY: ${deltaY}, previewTestId: ${JSON.stringify(previewTestId)},
        previewRect: {left: preview.left, top: preview.top, width: preview.width, height: preview.height}};
      // Synthetic events do not register a native active pointer; real input
      // exercises the same host handlers with browser capture available.
      object.setPointerCapture = () => {};
      target.dispatchEvent(new PointerEvent('pointerdown', pointerInit)); delete object.setPointerCapture;
      object.dispatchEvent(new PointerEvent('pointermove', {...pointerInit, clientX: clientX + ${deltaX}, clientY: clientY + ${deltaY}}));
    })()`);
  };
  const finishPointerDragSheetObject = async (_view: Bun.WebView) => {
    await view.evaluate(`(() => {const drag = window.__msheetSheetObjectDrag;
      document.querySelector('[data-testid="' + drag.previewTestId + '"]').dispatchEvent(new PointerEvent('pointerup', {...drag.pointerInit,
        clientX: drag.clientX + drag.deltaX, clientY: drag.clientY + drag.deltaY, buttons: 0})); delete window.__msheetSheetObjectDrag;})()`);
    await ui.saved();
  };
  const pointerDragSheetObjectThroughHitTarget = async (_view: Bun.WebView, testId: string) => {
    await beginPointerDragSheetObjectThroughHitTarget(view, testId); await finishPointerDragSheetObject(view);
  };
  return {clickButtonByLabel, clickByTestId, clickCheckboxByTestId, setColorInputByTestId, setRangeInputByTestId,
    setSelectValueByTestId, setTextInputByTestId, beginPointerDragSheetObjectThroughHitTarget,
    finishPointerDragSheetObject, pointerDragSheetObjectThroughHitTarget, setCellInput, setSelection, clickCell, pressKey, waitForExpression, assertSaved, visibility};
}
