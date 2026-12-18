import {clickWorkbookButton, runMenuCommand, waitForLazySurfaces, waitForMenuCommandEnabled} from "./workbook-test-controls";
import {test} from "bun:test";
import {origin, waitForExpression, ensureWebviewTmpDir, captureFailure} from "./harness";
test("replacement table row controls append body rows through deletion undo and persisted reload", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1100, height: 700, dataStore: "ephemeral"});
  const nameBox = '[data-testid="workbook-formula-bar"] input', formulaBar = 'textarea[aria-label="Formula bar"]';
  const goTo = async (cell: string) => {
    await view.evaluate(`(() => {const input = document.querySelector(${JSON.stringify(nameBox)}); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(cell)});
      input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
    await view.evaluate(`document.querySelector(${JSON.stringify(nameBox)}).dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `document.querySelector(${JSON.stringify(nameBox)})?.value`, cell);
  };
  const inputAt = async (cell: string, value: string) => {await goTo(cell); await waitForExpression(view, `document.querySelector(${JSON.stringify(formulaBar)})?.value`, value);};
  const editRow = async (id: string) => {
    if (!await view.evaluate(`!!document.querySelector('[data-testid="workbook-table-design-panel"]')`)) await runMenuCommand(view, "table-options"); await waitForLazySurfaces(view);
    await view.evaluate(`document.querySelector(${JSON.stringify(`[data-testid="workbook-table-row-${id}"]`)}).click()`);
    await waitForExpression(view, `!document.querySelector(${JSON.stringify(`[data-testid="workbook-table-row-${id}"]`)})?.disabled`, "true");
  };
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await goTo("A1");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus(); const clipboardData = new DataTransfer();
      clipboardData.setData('text/plain', ${JSON.stringify("Name\tQty\nTea\t2\nCoffee\t3")});
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));})()`);
    await waitForExpression(view, `document.querySelector(${JSON.stringify(formulaBar)})?.value`, "Name");
    // The paste selects the pasted range when it commits; wait for it before moving the selection.
    await waitForExpression(view, `document.querySelector(${JSON.stringify(nameBox)})?.value`, "A1:B3");
    await inputAt("A1", "Name");
    await clickWorkbookButton(view, "Create table");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-create-table-range"]')`, "true");
    await view.evaluate(`document.querySelector('[role="dialog"] button[type="submit"]').click()`);
    await waitForExpression(view, `document.querySelectorAll('button[data-testid^="workbook-table-filter-"]').length`, "2");
    await goTo("A3"); await editRow("insertAfter");
    await inputAt("A4", "");
    await waitForMenuCommandEnabled(view, "table-options", true);
    await editRow("insertBefore");
    await inputAt("A5", "");
    await waitForMenuCommandEnabled(view, "table-options", true);
    // The table design panel stays open after a row edit; its controls stay reachable inside the viewport.
    if (!await view.evaluate(`!!document.querySelector('[data-testid="workbook-table-design-panel"]')`)) await runMenuCommand(view, "table-options"); await waitForLazySurfaces(view);
    await view.evaluate(`document.querySelector('[data-testid="workbook-table-row-delete"]').scrollIntoView({block: 'nearest'})`);
    await waitForExpression(view, `(() => {const panel = document.querySelector('[data-testid="workbook-table-design-panel"]'); const rect = panel.getBoundingClientRect(); const button = document.querySelector('[data-testid="workbook-table-row-delete"]').getBoundingClientRect(); return rect.top >= 0 && rect.bottom <= innerHeight && button.top >= rect.top && button.bottom <= rect.bottom;})()`, "true");
    await captureFailure(view, "workbook-table-rows");
    await editRow("delete");
    await inputAt("A5", "");
    await waitForMenuCommandEnabled(view, "table-options", false);
    await view.click('button[aria-label="Undo"]');
    await inputAt("A5", "");
    await waitForMenuCommandEnabled(view, "table-options", true);
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState`, "saved");
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await inputAt("A1", "Name"); await inputAt("B3", "3"); await inputAt("A5", "");
    await waitForMenuCommandEnabled(view, "table-options", true);
  } catch (error) {await captureFailure(view, "workbook-table-rows-failure"); throw error;}
}, 45_000);
