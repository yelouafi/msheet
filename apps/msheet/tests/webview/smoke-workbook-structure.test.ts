import {expect, test} from "bun:test";
import {origin, waitForExpression, ensureWebviewTmpDir, captureFailure} from "./harness";
import {runMenuCommand} from "./workbook-test-controls";

/** Row and column commands are menu commands (Insert > Rows/Columns, Edit > Delete, Format > Hide and unhide, Data > Group and outline). */
const structureCommand = (axis: string, operation: string) => {
  const noun = axis === "row" ? "rows" : "columns";
  if (operation === "insertBefore") return axis === "row" ? "insert-rows-above" : "insert-columns-left";
  if (operation === "insertAfter") return axis === "row" ? "insert-rows-below" : "insert-columns-right";
  return `${operation}-${noun}`;
};

test("replacement row and column commands move formulas, undo and persist", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1200, height: 850, dataStore: "ephemeral"});
  const formula = `document.querySelector('textarea[aria-label="Formula bar"]')?.value`;
  const selectCommand = async (axis: string, operation: string) => {
    await runMenuCommand(view, structureCommand(axis, operation));
    await waitForExpression(view, `document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
  };
  const goTo = async (reference: string) => {
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="workbook-formula-bar"] input'); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(reference)});
      input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
    await view.evaluate(`document.querySelector('[data-testid="workbook-formula-bar"] input').dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
  };
  const history = async (key: string) => {
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'z', ctrlKey: true, shiftKey: ${key === "redo"}, bubbles: true, cancelable: true}));})()`);
  };
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', '3\\t=A1*2');
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));})()`);
    await waitForExpression(view, formula, "3");
    await selectCommand("row", "insertBefore"); await waitForExpression(view, formula, "");
    await goTo("B2"); await waitForExpression(view, formula, "=A2*2");
    await history("undo"); await goTo("B1"); await waitForExpression(view, formula, "=A1*2");
    await history("redo"); await goTo("B2"); await waitForExpression(view, formula, "=A2*2");
    await goTo("A2"); await selectCommand("column", "insertBefore");
    await goTo("C2"); await waitForExpression(view, formula, "=B2*2");
    await goTo("A1"); await selectCommand("row", "delete");
    await goTo("C1"); await waitForExpression(view, formula, "=B1*2");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    expect(await view.evaluate(`document.querySelector('[role="alert"]') === null`)).toBe(true);
    await captureFailure(view, "workbook-structure");
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await goTo("C1"); await waitForExpression(view, formula, "=B1*2");
  } catch (error) {await captureFailure(view, "workbook-structure-failure"); throw error;}
}, 30_000);

test("replacement hidden axes persist, skip during navigation and can be shown again", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1200, height: 850, dataStore: "ephemeral"});
  const nameBox = '[data-testid="workbook-formula-bar"] input';
  const goTo = async (reference: string) => {
    await view.evaluate(`(() => {const input = document.querySelector(${JSON.stringify(nameBox)}); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(reference)});
      input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
    await view.evaluate(`document.querySelector(${JSON.stringify(nameBox)}).dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
  };
  const operation = async (axis: string, value: string) => {
    await runMenuCommand(view, structureCommand(axis, value));
    await waitForExpression(view, `document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
  };
  const navigate = async (key: string, label: string) => {
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {key: ${JSON.stringify(key)}, bubbles: true, cancelable: true}));})()`);
    await waitForExpression(view, `document.querySelector(${JSON.stringify(nameBox)})?.value`, label);
  };
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await goTo("A2"); await operation("row", "hide");
    await waitForExpression(view, `document.querySelector(${JSON.stringify(nameBox)})?.value`, "A3");
    await goTo("B1"); await operation("column", "hide");
    await waitForExpression(view, `document.querySelector(${JSON.stringify(nameBox)})?.value`, "C1");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await goTo("A1"); await navigate("ArrowDown", "A3"); await navigate("ArrowRight", "C3");
    await captureFailure(view, "workbook-hidden-axes");
    await operation("row", "show"); await operation("column", "show");
    await navigate("ArrowUp", "C2"); await navigate("ArrowLeft", "B2");
    expect(await view.evaluate(`document.querySelector('[role="alert"]') === null`)).toBe(true);
  } catch (error) {await captureFailure(view, "workbook-hidden-axes-failure"); throw error;}
}, 30_000);

test("replacement outline controls collapse, persist and expand row and column groups", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1200, height: 850, dataStore: "ephemeral"});
  const nameBox = '[data-testid="workbook-formula-bar"] input';
  const goTo = async (reference: string) => {
    await view.evaluate(`(() => {const input = document.querySelector(${JSON.stringify(nameBox)}); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(reference)});
      input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
    await view.evaluate(`document.querySelector(${JSON.stringify(nameBox)}).dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
  };
  const operation = async (axis: string, value: string) => {
    await runMenuCommand(view, structureCommand(axis, value));
    await waitForExpression(view, `document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
  };
  const toggle = async (axis: string, expected: string) => {
    await waitForExpression(view, `document.querySelector('[data-testid^="workbook-outline-${axis}-"]')?.disabled === false`, "true");
    if (!await view.evaluate(`!!document.querySelector('[data-testid="workbook-outline-popover-${axis}-panel"][role="dialog"]')`))
      await runMenuCommand(view, axis === "row" ? "outline-rows" : "outline-columns");
    await view.evaluate(`(() => {const button = document.querySelector('[data-testid^="workbook-outline-${axis}-"]'); button.focus(); button.click();})()`);
    await waitForExpression(view, `document.querySelector('[data-testid^="workbook-outline-${axis}-"]')?.textContent`, expected);
  };
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await goTo("A2"); await operation("row", "group"); await toggle("row", "Expand rows 2–2");
    await waitForExpression(view, `document.querySelector(${JSON.stringify(nameBox)})?.value`, "A3");
    await goTo("B1"); await operation("column", "group"); await toggle("column", "Expand columns B–B");
    await waitForExpression(view, `document.querySelector(${JSON.stringify(nameBox)})?.value`, "C1");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid^="workbook-outline-row-"]')?.textContent`, "Expand rows 2–2");
    await toggle("row", "Collapse rows 2–2"); await toggle("column", "Collapse columns B–B");
    // Applying an outline group closed its popover.
    await waitForExpression(view, `!document.querySelector('[data-testid^="workbook-outline-popover-"][role="dialog"]')`, "true");
    await goTo("A2");
    await view.click('[data-testid^="workbook-outline-control-row-"]');
    await waitForExpression(view, `document.querySelector('[data-testid^="workbook-outline-control-row-"]')?.getAttribute('aria-expanded')`, "false");
    await waitForExpression(view, `document.querySelector(${JSON.stringify(nameBox)})?.value`, "A3");
    await view.click('[data-testid="workbook-outline-level-row-2"]');
    await waitForExpression(view, `document.querySelector('[data-testid^="workbook-outline-control-row-"]')?.getAttribute('aria-expanded')`, "true");
    await view.click('[data-testid^="workbook-outline-control-column-"]');
    await waitForExpression(view, `document.querySelector('[data-testid^="workbook-outline-control-column-"]')?.getAttribute('aria-expanded')`, "false");
    await view.click('[data-testid="workbook-outline-level-column-2"]');
    await waitForExpression(view, `document.querySelector('[data-testid^="workbook-outline-control-column-"]')?.getAttribute('aria-expanded')`, "true");
    expect(await view.evaluate(`document.activeElement?.getAttribute('data-testid')`)).toBe("workbook-grid");
    await captureFailure(view, "workbook-outlines");
    await goTo("A2"); await operation("row", "ungroup");
    await goTo("B1"); await operation("column", "ungroup");
    expect(await view.evaluate(`document.querySelector('[data-testid^="workbook-outline-"]') === null`)).toBe(true);
    expect(await view.evaluate(`document.querySelector('[role="alert"]') === null`)).toBe(true);
  } catch (error) {await captureFailure(view, "workbook-outlines-failure"); throw error;}
}, 30_000);

test("replacement context menus preserve selected rows, group and undo from the keyboard", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1200, height: 850, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); const rect = grid.getBoundingClientRect();
      grid.dispatchEvent(new MouseEvent('contextmenu', {clientX: rect.left + 20, clientY: rect.top + 60, bubbles: true, cancelable: true}));})()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-context-menu"]')`, "true");
    await view.evaluate(`document.querySelector('[data-testid="workbook-context-row.group"]').scrollIntoView({block:'nearest'})`);
    await view.click('[data-testid="workbook-context-row.group"]');
    await waitForExpression(view, `!!document.querySelector('[data-testid^="workbook-outline-control-row-"]')`, "true");
    await waitForExpression(view, `document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
    await view.evaluate(`document.querySelector('[data-testid="workbook-grid"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'F10', shiftKey: true, bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-context-row.ungroup"]')`, "true");
    await captureFailure(view, "workbook-context-menu");
    expect(await view.evaluate(`(() => {const menu = document.querySelector('[data-testid="workbook-context-menu"]').getBoundingClientRect();
      const grid = document.querySelector('[data-testid="workbook-grid"]').getBoundingClientRect();
      return menu.left >= grid.left && menu.top >= grid.top && menu.right <= grid.right && menu.bottom <= grid.bottom;})()`)).toBe(true);
    await view.evaluate(`document.querySelector('[data-testid="workbook-context-row.ungroup"]').scrollIntoView({block:'nearest'})`);
    await view.click('[data-testid="workbook-context-row.ungroup"]');
    await waitForExpression(view, `document.querySelector('[data-testid^="workbook-outline-control-row-"]') === null`, "true");
    await view.evaluate(`document.querySelector('[data-testid="workbook-grid"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'z', ctrlKey: true, bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `!!document.querySelector('[data-testid^="workbook-outline-control-row-"]')`, "true");
    expect(await view.evaluate(`document.querySelector('[role="alert"]') === null`)).toBe(true);
  } catch (error) {await captureFailure(view, "workbook-context-menu-failure"); throw error;}
}, 30_000);
