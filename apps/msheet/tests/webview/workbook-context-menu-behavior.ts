import {expect} from "bun:test";
import {DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT} from "@msheet/core/spreadsheet-defaults";
import {openWorkbookBrowser} from "./workbook-browser";
type Browser = Awaited<ReturnType<typeof openWorkbookBrowser>>;
const menu = '[data-testid="workbook-context-menu"]';
async function pointer(view: Bun.WebView, x: number, y: number, context = false) {
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect();
    const init = {bubbles: true, cancelable: true, clientX: rect.left + ${x}, clientY: rect.top + ${y}, button: ${context ? 2 : 0}, pointerId: 1, pointerType: 'mouse', isPrimary: true};
    if (${context}) grid.dispatchEvent(new MouseEvent('contextmenu', init));
    else {grid.dispatchEvent(new PointerEvent('pointerdown', {...init, buttons: 1})); grid.dispatchEvent(new PointerEvent('pointerup', {...init, buttons: 0}));}})()`);
}
export const cellMenu = (view: Bun.WebView, row: number, col: number) => pointer(view, 50 + (col + 0.5) * DEFAULT_COL_WIDTH, 24 + (row + 0.5) * DEFAULT_ROW_HEIGHT, true);
export const clickWorkbookCell = (view: Bun.WebView, row: number, col: number) => pointer(view, 50 + (col + 0.5) * DEFAULT_COL_WIDTH, 24 + (row + 0.5) * DEFAULT_ROW_HEIGHT);
async function copy(view: Bun.WebView, ui: Browser) {
  const text = await view.evaluate(`(() => {const data = new DataTransfer(); document.querySelector('${ui.grid}').dispatchEvent(new ClipboardEvent('copy', {bubbles: true, cancelable: true, clipboardData: data})); return data.getData('text/plain');})()`);
  return text;
}
async function ready(ui: Browser, kind: "Cell" | "Row" | "Column") {await ui.wait(`document.querySelector('${menu}')?.getAttribute('aria-label')`, `${kind} actions`);}
async function items(view: Bun.WebView, ids: readonly string[], enabled = true) {
  for (const id of ids) {
    if (id.startsWith("pasteSpecial.")) {
      await view.click('[data-testid="workbook-context-pasteSpecial-trigger"]');
    }
    expect(await view.evaluate(`(() => {const item = document.querySelector('[data-testid="workbook-context-${id}"]'); return !!item && ${enabled ? "!item.disabled" : "true"};})()`), id).toBe(true);
  }
}
async function run(view: Bun.WebView, ui: Browser, id: string, keyboard = false) {
  if (id.startsWith("pasteSpecial.")) await view.click('[data-testid="workbook-context-pasteSpecial-trigger"]');
  const selector = `[data-testid="workbook-context-${id}"]`;
  await view.evaluate(`document.querySelector('${selector}').scrollIntoView({block: 'nearest'})`);
  if (keyboard) {await view.evaluate(`document.querySelector('${selector}').focus()`); await view.press("Enter");}
  else await view.click(selector);
  await ui.wait(`!document.querySelector('${menu}')`); await ui.saved();
}

async function undo(view: Bun.WebView, ui: Browser, expected: Awaited<ReturnType<Browser["document"]>>) {
  await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="Undo"]'); await ui.saved(); expect(await ui.document()).toEqual(expected);
}
export async function exerciseCellContextMenu(view: Bun.WebView, origin: string, nativeKeys = false) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("=1+1"); await ui.value("=1+1");
  expect(await copy(view, ui)).toBe("2"); const before = await ui.document();
  // A trusted click activates the native browser before sending an OS key.
  if (nativeKeys) await view.click('[data-testid="active-cell-label"]');
  await ui.goTo("B1"); await cellMenu(view, 0, 1); await ready(ui, "Cell");
  await items(view, ["cut", "copy", "paste", "clear.content", "row.insertBefore", "column.insertBefore"]);
  await ui.wait(`!!document.querySelector('${menu} [role="group"][aria-label="Paste special"]')`);
  await items(view, ["pasteSpecial.values", "pasteSpecial.formats", "pasteSpecial.formula", "pasteSpecial.column-width"]);
  expect(await ui.document()).toEqual(before);
  await run(view, ui, "pasteSpecial.values", nativeKeys); await ui.value("2");
  expect(await ui.cell(0, 0)).toMatchObject({input: "=1+1"}); expect(await ui.cell(0, 1)).toMatchObject({input: "2", source: {kind: "number"}});
  const pasted = await ui.document(); await undo(view, ui, before);
  await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="Redo"]'); await ui.goTo("B1"); await ui.value("2"); expect(await ui.document()).toEqual(pasted);
  for (const [id, target] of [["row.insertBefore", "B2"], ["column.insertBefore", "C1"]] as const) {
    await ui.goTo("B1"); await cellMenu(view, 0, 1); await ready(ui, "Cell"); await run(view, ui, id);
    await ui.goTo(target); await ui.value("2"); await undo(view, ui, pasted);
  }
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(pasted);
}
export async function exerciseAxisContextMenus(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("Anchor"); await ui.value("Anchor");
  expect(await copy(view, ui)).toBe("Anchor"); const before = await ui.document();
  await pointer(view, 50 + 1.5 * DEFAULT_COL_WIDTH, 12);
  await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "B1:B100");
  await cellMenu(view, 5, 1); await ready(ui, "Column");
  await items(view, ["cut", "copy", "paste", "clear.content", "column.hide", "column.insertBefore", "pasteSpecial.column-width"]);
  expect(await view.evaluate(`!!document.querySelector('[data-testid="workbook-context-row.insertBefore"]')`)).toBe(false);
  await ui.key("Escape"); await pointer(view, 25, 24 + 4.5 * DEFAULT_ROW_HEIGHT);
  await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "A5:Z5");
  await cellMenu(view, 4, 3); await ready(ui, "Row");
  await items(view, ["cut", "copy", "paste", "clear.content", "row.hide", "row.insertBefore", "pasteSpecial.values", "pasteSpecial.formats", "pasteSpecial.formula"]);
  expect(await view.evaluate(`!!document.querySelector('[data-testid="workbook-context-column.insertBefore"]')`)).toBe(false);
  expect(await view.evaluate(`!!document.querySelector('[data-testid="workbook-context-pasteSpecial.column-width"]')`)).toBe(false);
  expect(await ui.document()).toEqual(before);
  await run(view, ui, "row.hide"); expect((await ui.document()).sheets["sheet-1"]!.hiddenRows).toEqual({4: true});
  // The next visible row now occupies the hidden row's former position.
  await pointer(view, 25, 24 + 4.5 * DEFAULT_ROW_HEIGHT, true); await ready(ui, "Row"); await items(view, ["row.show"]);
  await run(view, ui, "row.show"); expect((await ui.document()).sheets["sheet-1"]!.hiddenRows).toEqual({});
  const shown = await ui.document();
  await pointer(view, 50 + 1.5 * DEFAULT_COL_WIDTH, 12, true); await ready(ui, "Column");
  await run(view, ui, "column.hide"); expect((await ui.document()).sheets["sheet-1"]!.hiddenColumns).toEqual({1: true});
  const hidden = await ui.document();
  await pointer(view, 50 + 1.5 * DEFAULT_COL_WIDTH, 12, true); await ready(ui, "Column"); await items(view, ["column.show"]);
  await ui.key("Escape"); await undo(view, ui, shown);
  await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="Redo"]'); await ui.saved(); expect(await ui.document()).toEqual(hidden);
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(hidden);
}
export const contextMenuScenarios = [
  ["shows a grid context menu with clipboard and structural commands", exerciseCellContextMenu],
  ["shows row and column scoped menus when right-clicking inside selected axes", exerciseAxisContextMenus],
] as const;
