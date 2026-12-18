import {clickWorkbookButton, runMenuCommand, waitForLazySurfaces} from "./workbook-test-controls";
import {test} from "bun:test";
import {origin, waitForExpression, ensureWebviewTmpDir, captureFailure} from "./harness";
test("replacement table column controls include boundary columns through undo and persisted reload", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1100, height: 850, dataStore: "ephemeral"});
  const nameBox = '[data-testid="workbook-formula-bar"] input', formulaBar = 'textarea[aria-label="Formula bar"]';
  const goTo = async (cell: string) => {
    await view.evaluate(`(() => {const input = document.querySelector(${JSON.stringify(nameBox)}); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(cell)});
      input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
    await view.evaluate(`document.querySelector(${JSON.stringify(nameBox)}).dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `document.querySelector(${JSON.stringify(nameBox)})?.value`, cell);
  };
  const inputAt = async (cell: string, value: string) => {await goTo(cell); await waitForExpression(view, `document.querySelector(${JSON.stringify(formulaBar)})?.value`, value);};
  const editColumn = async (id: string) => {
    if (!await view.evaluate(`!!document.querySelector('[data-testid="workbook-table-design-panel"]')`)) await runMenuCommand(view, "table-options"); await waitForLazySurfaces(view);
    const selected = await view.evaluate(`document.querySelector(${JSON.stringify(nameBox)}).value`);
    await view.evaluate(`document.querySelector(${JSON.stringify(`[data-testid="workbook-table-column-${id}"]`)}).click()`);
    // The edit selects the edited column band; the panel stays open, so wait for that selection before navigating.
    await waitForExpression(view, `document.querySelector(${JSON.stringify(nameBox)}).value !== ${JSON.stringify(selected)}`, "true");
    await waitForExpression(view, `!document.querySelector(${JSON.stringify(`[data-testid="workbook-table-column-${id}"]`)})?.disabled`, "true");
  };
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await goTo("A1");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus(); const clipboardData = new DataTransfer();
      clipboardData.setData('text/plain', ${JSON.stringify("Name\tQty\nTea\t2\nCoffee\t3")});
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));})()`);
    await waitForExpression(view, `document.querySelector(${JSON.stringify(formulaBar)})?.value`, "Name");
    await inputAt("A1", "Name");
    await clickWorkbookButton(view, "Create table");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-create-table-range"]')`, "true");
    await view.evaluate(`document.querySelector('[role="dialog"] button[type="submit"]').click()`);
    await waitForExpression(view, `document.querySelectorAll('button[data-testid^="workbook-table-filter-"]').length`, "2");
    await waitForExpression(view, `!document.querySelector('[role="dialog"]') && document.activeElement?.getAttribute('data-testid') === 'workbook-grid'`, "true");
    await goTo("A1"); await editColumn("insertBefore");
    await inputAt("A1", "Column1"); await inputAt("B1", "Name"); await inputAt("C3", "3");
    await goTo("C1"); await editColumn("insertAfter");
    await inputAt("D1", "Column4");
    await captureFailure(view, "workbook-table-columns");
    await editColumn("delete");
    await inputAt("D1", "");
    await view.click('button[aria-label="Undo"]');
    await inputAt("D1", "Column4");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState`, "saved");
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await inputAt("A1", "Column1"); await inputAt("D1", "Column4"); await inputAt("C3", "3");
  } catch (error) {await captureFailure(view, "workbook-table-columns-failure"); throw error;}
}, 45_000);
