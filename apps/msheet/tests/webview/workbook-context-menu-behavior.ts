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
/** The cell context menu's submenu for each nested item id. Header and select-all menus keep these items flat,
 * except Paste special, Table and PivotTable selection, which nest in every menu. */
const contextItemSubmenus: Readonly<Record<string, string>> = {
  "row.insertBefore": "insert", "row.insertAfter": "insert", "column.insertBefore": "insert", "column.insertAfter": "insert",
  "cellShift.insert.row": "insert", "cellShift.insert.column": "insert",
  "row.delete": "delete", "column.delete": "delete", "cellShift.delete.row": "delete", "cellShift.delete.column": "delete",
  "clear.content": "clear", "clear.formatting": "clear", "clear.all": "clear",
  filterByCellValue: "filter", createFilter: "filter", clearFilter: "filter", reapplyFilter: "filter",
  "fill.down": "fill", "fill.up": "fill", "fill.left": "fill", "fill.right": "fill",
  trimWhitespace: "dataTools", removeDuplicates: "dataTools", dataValidation: "dataTools",
};
const everyMenuSubmenu = (id: string) => id.startsWith("pasteSpecial.") ? "pasteSpecial" : id.startsWith("table.") ? "table"
  : id.startsWith("pivot.select.") ? "pivotSelection" : undefined;
async function present(view: Bun.WebView, expression: string, what: string, timeout = 6000) {
  const deadline = Date.now() + timeout;
  do {if (await view.evaluate(expression)) return; await Bun.sleep(50);} while (Date.now() < deadline);
  throw new Error(`Timed out waiting for ${what}`);
}
/** Waits for the open context menu, opens the submenu holding `id` (by the menu kind's grouping) and returns a selector
 * scoped to that parent menu: a root item must sit directly in the root menu, a nested one inside its submenu. The scoped
 * selector must match exactly one item; a missing trigger or item fails instead of being skipped. */
export async function openContextItem(view: Bun.WebView, id: string, kind: "cell" | "row" | "column" | "all" = "cell") {
  await present(view, `!!document.querySelector('${menu}')`, "the context menu");
  const submenu = everyMenuSubmenu(id) ?? (kind === "cell" ? contextItemSubmenus[id] : undefined);
  const item = `[data-testid="workbook-context-${id}"]`;
  let selector = `${menu} > [role="group"] > ${item}`;
  if (submenu) {
    const trigger = `${menu} > [role="group"] > [data-testid="workbook-context-${submenu}-trigger"]`;
    const parent = `${menu} [data-testid="workbook-context-${submenu}-menu"]`;
    await present(view, `!!document.querySelector('${trigger}')`, `the ${submenu} submenu trigger`);
    if (!await view.evaluate(`!!document.querySelector('${parent}')`)) {
      await view.evaluate(`document.querySelector('${trigger}').scrollIntoView({block: 'nearest'})`);
      await view.click(trigger);
    }
    await present(view, `!!document.querySelector('${parent}')`, `the ${submenu} submenu`);
    selector = `${parent} > ${item}`;
  }
  await present(view, `document.querySelectorAll('${selector}').length === 1`, `context menu item ${id} in its parent menu`);
  await view.evaluate(`document.querySelector('${selector}').scrollIntoView({block: 'nearest'})`);
  return selector;
}
async function copy(view: Bun.WebView, ui: Browser) {
  const text = await view.evaluate(`(() => {const data = new DataTransfer(); document.querySelector('${ui.grid}').dispatchEvent(new ClipboardEvent('copy', {bubbles: true, cancelable: true, clipboardData: data})); return data.getData('text/plain');})()`);
  return text;
}
async function ready(ui: Browser, kind: "Cell" | "Row" | "Column") {await ui.wait(`document.querySelector('${menu}')?.getAttribute('aria-label')`, `${kind} actions`);}
async function items(view: Bun.WebView, ids: readonly string[], kind: "cell" | "row" | "column" = "cell", enabled = true) {
  for (const id of ids) {
    const selector = await openContextItem(view, id, kind);
    expect(await view.evaluate(`(() => {const item = document.querySelector('${selector}'); return !!item && ${enabled ? "!item.disabled" : "true"};})()`), id).toBe(true);
  }
}
async function run(view: Bun.WebView, ui: Browser, id: string, keyboard = false, kind: "cell" | "row" | "column" = "cell") {
  const selector = await openContextItem(view, id, kind);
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
  await items(view, ["cut", "copy", "paste", "clear.content", "column.hide", "column.insertBefore", "pasteSpecial.column-width"], "column");
  expect(await view.evaluate(`!!document.querySelector('[data-testid="workbook-context-row.insertBefore"]')`)).toBe(false);
  await ui.key("Escape"); await pointer(view, 25, 24 + 4.5 * DEFAULT_ROW_HEIGHT);
  await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "A5:Z5");
  await cellMenu(view, 4, 3); await ready(ui, "Row");
  await items(view, ["cut", "copy", "paste", "clear.content", "row.hide", "row.insertBefore", "pasteSpecial.values", "pasteSpecial.formats", "pasteSpecial.formula"], "row");
  expect(await view.evaluate(`!!document.querySelector('[data-testid="workbook-context-column.insertBefore"]')`)).toBe(false);
  expect(await view.evaluate(`!!document.querySelector('[data-testid="workbook-context-pasteSpecial.column-width"]')`)).toBe(false);
  expect(await ui.document()).toEqual(before);
  await run(view, ui, "row.hide", false, "row"); expect((await ui.document()).sheets["sheet-1"]!.hiddenRows).toEqual({4: true});
  // The next visible row now occupies the hidden row's former position.
  await pointer(view, 25, 24 + 4.5 * DEFAULT_ROW_HEIGHT, true); await ready(ui, "Row"); await items(view, ["row.show"], "row");
  await run(view, ui, "row.show", false, "row"); expect((await ui.document()).sheets["sheet-1"]!.hiddenRows).toEqual({});
  const shown = await ui.document();
  await pointer(view, 50 + 1.5 * DEFAULT_COL_WIDTH, 12, true); await ready(ui, "Column");
  await run(view, ui, "column.hide", false, "column"); expect((await ui.document()).sheets["sheet-1"]!.hiddenColumns).toEqual({1: true});
  const hidden = await ui.document();
  await pointer(view, 50 + 1.5 * DEFAULT_COL_WIDTH, 12, true); await ready(ui, "Column"); await items(view, ["column.show"], "column");
  await ui.key("Escape"); await undo(view, ui, shown);
  await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="Redo"]'); await ui.saved(); expect(await ui.document()).toEqual(hidden);
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(hidden);
}
/** Moves the pointer to a viewport point as a browser reports it: the element under the point (by hit-testing, so a
 * `pointer-events: none` element never receives it) gets mouseover after the previous one gets mouseout, then mousemove. */
const movePointerTo = (view: Bun.WebView, x: number, y: number) => view.evaluate(`(() => {
  const to = document.elementFromPoint(${x}, ${y}), from = window.__hoverIntentPointer ?? null;
  if (!to) throw new Error('Nothing under the pointer at ${x},${y}');
  const init = {bubbles: true, cancelable: true, clientX: ${x}, clientY: ${y}};
  if (to !== from) {
    from?.dispatchEvent(new MouseEvent('mouseout', {...init, relatedTarget: to}));
    to.dispatchEvent(new MouseEvent('mouseover', {...init, relatedTarget: from}));
  }
  to.dispatchEvent(new MouseEvent('mousemove', init)); window.__hoverIntentPointer = to;
  return to.closest('[data-testid]')?.getAttribute('data-testid') ?? '';})()`) as Promise<string>;
const center = async (view: Bun.WebView, selector: string) => await view.evaluate(`(() => {const rect = document.querySelector('${selector}').getBoundingClientRect();
  return [rect.left + rect.width / 2, rect.top + rect.height / 2];})()`) as [number, number];
export async function exerciseSubmenuHoverIntent(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("1"); await ui.value("1");
  await ui.goTo("B2"); await cellMenu(view, 1, 1); await ready(ui, "Cell");
  const trigger = (id: string) => `${menu} > [role="group"] > [data-testid="workbook-context-${id}-trigger"]`;
  const submenu = (id: string) => `${menu} [data-testid="workbook-context-${id}-menu"]`;
  const open = () => view.evaluate(`['insert', 'delete'].filter(id => document.querySelector('${menu} [data-testid="workbook-context-' + id + '-menu"]'))`);
  const insertAt = await center(view, trigger("insert"));
  expect(await movePointerTo(view, ...insertAt)).toBe("workbook-context-insert-trigger");
  await present(view, `!!document.querySelector('${submenu("insert")}')`, "the Insert submenu");
  // Diagonal: from the Insert trigger across the Delete trigger to Insert's lowest item, about 40 ms per step (well
  // under the delay), hit-testing every point on the way.
  const lower = `${submenu("insert")} > [data-testid="workbook-context-cellShift.insert.column"]`;
  const deleteAt = await center(view, trigger("delete")), lowerAt = await center(view, lower);
  const path: string[] = [];
  for (const t of [0, 0.5, 1]) {
    await Bun.sleep(40);
    path.push(await movePointerTo(view, deleteAt[0] + (lowerAt[0] - deleteAt[0]) * t, deleteAt[1] + (lowerAt[1] - deleteAt[1]) * t));
  }
  expect(path[0]).toBe("workbook-context-delete-trigger");
  expect(path[path.length - 1]).toBe("workbook-context-cellShift.insert.column");
  await Bun.sleep(450);
  expect(await open()).toEqual(["insert"]);
  // Resting on Delete past the delay switches to it.
  expect(await movePointerTo(view, ...deleteAt)).toBe("workbook-context-delete-trigger");
  await Bun.sleep(450);
  expect(await open()).toEqual(["delete"]);
  await ui.key("Escape"); await ui.wait(`!document.querySelector('${menu}')`);
}
export const contextMenuScenarios = [
  ["shows a grid context menu with clipboard and structural commands", exerciseCellContextMenu],
  ["shows row and column scoped menus when right-clicking inside selected axes", exerciseAxisContextMenus],
  ["keeps the open submenu while the pointer crosses a sibling trigger on its way, and switches after resting", exerciseSubmenuHoverIntent],
] as const;
