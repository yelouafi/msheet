import {expect} from "bun:test";
import {DEFAULT_ROW_HEIGHT} from "@msheet/core/spreadsheet-defaults";
import {openWorkbookBrowser} from "./workbook-browser";

export async function exerciseLinkedStructuralHistory(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin);
  await ui.goTo("A2"); await ui.paste("10\t=A2*2"); await ui.goTo("A2"); await ui.goTo("Tracked");
  await ui.goTo("C2"); await ui.paste("=Tracked+1"); await ui.goTo("D2:E2");
  if (await view.evaluate(`document.querySelector('[data-testid="workbook-formatting-toolbar"]').dataset.layoutMode !== 'full'`))
    await view.click('[data-testid="workbook-formatting-toolbar"] button[aria-label="More tools"]');
  await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="workbook-formatting-toolbar"] button')).find(button => button.textContent.trim() === 'Merge cells').click()`);
  await ui.saved();
  const verify = async (dataRow: number) => {
    for (const row of [1, 2]) for (const [col, input, value] of [[0, "10", 10], [1, `=A${dataRow + 1}*2`, 20], [2, "=Tracked+1", 11]] as const) {
      const cell = await ui.cell(row, col);
      if (row === dataRow) expect(cell).toMatchObject({input, value: {kind: "number", value}}); else expect(cell).toBeUndefined();
    }
    const doc = await ui.document();
    expect(Object.values(doc.namedRanges).find(name => name.name === "Tracked")).toMatchObject({sheetId: "sheet-1", start: {row: dataRow, col: 0}, end: {row: dataRow, col: 0}});
    expect(Object.values(doc.sheets[doc.sheetOrder[0]].merges)).toEqual([{start: {row: dataRow, col: 3}, end: {row: dataRow, col: 4}}]);
    return doc;
  };
  const before = await verify(1);
  const header = async (context: boolean) => {await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'), rect = grid.getBoundingClientRect();
    const init = {clientX: rect.left + 25, clientY: rect.top + ${24 + 1.5 * DEFAULT_ROW_HEIGHT}, bubbles: true, cancelable: true, button: ${context ? 2 : 0}, pointerId: 1, pointerType: 'mouse', isPrimary: true};
    if (${context}) grid.dispatchEvent(new MouseEvent('contextmenu', init));
    else {grid.dispatchEvent(new PointerEvent('pointerdown', {...init, buttons: 1})); grid.dispatchEvent(new PointerEvent('pointerup', {...init, buttons: 0}));}})()`);};
  await header(false); await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "A2:Z2");
  await header(true); await ui.wait(`document.querySelector('[data-testid="workbook-context-menu"]')?.getAttribute('aria-label')`, "Row actions");
  await view.evaluate(`document.querySelector('[data-testid="workbook-context-row.insertBefore"]').scrollIntoView({block: 'nearest'})`);
  await view.click('[data-testid="workbook-context-row.insertBefore"]'); await ui.wait(`!document.querySelector('[data-testid="workbook-context-menu"]')`);
  const shifted = await verify(2);
  await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="Undo"]'); expect(await verify(1)).toEqual(before);
  await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="Redo"]'); expect(await verify(2)).toEqual(shifted);
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await verify(2)).toEqual(shifted);
}
