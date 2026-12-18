// @vitest-environment jsdom
// The toolbar overflow holds only collapsed toolbar groups (docs/ui-shell.md, "Toolbar"). Every control that used to live
// there is a menu bar command with the finder's command id, and file and chart commands run without any mounted button.
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import * as runtimeApi from "@msheet/workbook-runtime";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {appMenuItem, runAppMenuCommand} from "./workbook-toolbar-test-helpers";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("The workspace must not load the legacy store.");});
afterEach(() => {cleanup(); vi.restoreAllMocks(); vi.unstubAllGlobals(); localStorage.clear();});

const sheetId = "sheet-1";
const emptyLibrary = {activeId: "active", list: async () => [], open: async () => {}, rename: async () => {}, duplicate: async () => {},
  remove: async () => {}, download: async () => {}, reloadSaved: async () => {}, saveAsNew: async () => {}};

/** A wide, measured toolbar: every group fits, so the overflow is closed and its trigger hidden. */
async function mount(setup?: (session: WorkbookSession) => unknown) {
  vi.stubGlobal("ResizeObserver", class {observe() {} unobserve() {} disconnect() {}});
  vi.spyOn(HTMLElement.prototype, "clientWidth", "get").mockImplementation(function(this: HTMLElement) {
    return this.dataset.testid?.endsWith("toolbar-content") ? 2000 : 0;
  });
  vi.spyOn(HTMLElement.prototype, "scrollWidth", "get").mockImplementation(function(this: HTMLElement) {
    return this.dataset.testid?.endsWith("toolbar-content") ? 1900 : 0;
  });
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("Name\tValue\nA\t10\nB\t20");
  session.goTo("A1:B3");
  await setup?.(session);
  const host = {onNewWorkbook: vi.fn(), onSaveCopy: vi.fn(async () => {}), onDownloadXlsx: vi.fn(async () => {}), onOpenFile: vi.fn(async () => {})};
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={() => {}} {...host}
    library={emptyLibrary} onDisplayLanguageChange={() => {}} viewport={{width: 800, height: 400, scrollLeft: 0, scrollTop: 0}} />);
  const toolbar = view.getByTestId("workbook-command-toolbar");
  expect(toolbar.dataset.layoutMode).toBe("full");
  expect(within(toolbar).getByTestId("workbook-command-toolbar-more").hidden).toBe(true);
  expect(within(toolbar).getByTestId("workbook-command-toolbar-overflow").hidden).toBe(true);
  return {view, session, ...host, dispose: () => act(async () => {view.unmount(); controller.dispose(); session.dispose();})};
}
const dialogNames = () => within(document.body).queryAllByRole("dialog").map(dialog => dialog.getAttribute("aria-label")
  ?? document.getElementById(dialog.getAttribute("aria-labelledby") ?? "")?.textContent);
/** Lets a menu or finder command settle before the next user action (they run one at a time). */
const settle = () => act(async () => {});

it("runs File New, Open, Save as (native and XLSX) and Print, and finder Insert chart, with the overflow closed", async () => {
  const host = await mount();
  try {
    const {container} = host.view;
    runAppMenuCommand(container, "file-new-workbook"); await settle();
    expect(host.onNewWorkbook).toHaveBeenCalledTimes(1);
    // The file picker opens synchronously inside the menu item's click (a browser user-gesture requirement).
    const picks: (string | undefined)[] = [];
    vi.spyOn(within(container).getByTestId("workbook-open-file"), "click").mockImplementation(() => {picks.push(window.event?.type);});
    runAppMenuCommand(container, "file-open-workbook");
    expect(picks).toEqual(["click"]);
    await settle();
    for (const format of ["msheet workbook (.msheet)", "Excel workbook (.xlsx)"]) {
      runAppMenuCommand(container, "file-save-as");
      const saveAs = await within(document.body).findByRole("dialog", {name: "Save a copy to your computer"});
      fireEvent.click(within(saveAs).getByRole("radio", {name: format}));
      fireEvent.click(within(saveAs).getByRole("button", {name: "Download"}));
      await waitFor(() => expect(dialogNames()).toEqual([]));
    }
    expect(host.onSaveCopy.mock.calls).toEqual([["Untitled spreadsheet"]]);
    expect(host.onDownloadXlsx.mock.calls).toEqual([["Untitled spreadsheet"]]);
    runAppMenuCommand(container, "print"); await settle();
    expect(within(container).getByTestId("print-preview")).toBeTruthy();
    fireEvent.keyDown(document.activeElement!, {key: "Escape"});
    await waitFor(() => expect(within(container).queryByTestId("print-preview")).toBeNull());
    fireEvent.keyDown(within(container).getByTestId("workbook-grid"), {key: "/", altKey: true});
    const finder = within(document.body).getByRole("dialog", {name: "Command finder"});
    fireEvent.change(within(finder).getByTestId("command-finder-input"), {target: {value: "Insert chart"}});
    const option = within(finder).getByRole("option", {name: /Insert chart/});
    expect(option.getAttribute("data-command-id")).toBe("insert-chart");
    fireEvent.click(option);
    await waitFor(() => expect(host.session.snapshot().workbook.document().sheetObjects["object-1"]?.chart).toBeDefined());
    expect(host.session.snapshot().history.undoDepth).toBe(2);
    expect(host.onOpenFile).not.toHaveBeenCalled();
  } finally {await host.dispose();}
});

type Shortcut = [name: string, key: {key: string; ctrlKey?: boolean; shiftKey?: boolean; altKey?: boolean; code?: string},
  check: (host: Awaited<ReturnType<typeof mount>>, picks: string[]) => void | Promise<void>];
const shortcuts: Shortcut[] = [
  ["Ctrl+N", {key: "n", ctrlKey: true}, host => expect(host.onNewWorkbook).toHaveBeenCalledTimes(1)],
  ["Ctrl+O", {key: "o", ctrlKey: true}, (_host, picks) => expect(picks).toEqual(["keydown"])],
  ["Ctrl+Shift+S", {key: "S", ctrlKey: true, shiftKey: true}, async host => {
    await waitFor(() => expect(dialogNames()).toEqual(["Save a copy to your computer"])); expect(host.onSaveCopy).not.toHaveBeenCalled();}],
  ["Ctrl+P", {key: "p", ctrlKey: true}, host => expect(within(host.view.container).getByTestId("print-preview")).toBeTruthy()],
  ["Alt+/", {key: "/", altKey: true}, () => expect(dialogNames()).toEqual(["Command finder"])],
  ["Ctrl+Shift+P", {key: "P", ctrlKey: true, shiftKey: true}, () => expect(dialogNames()).toEqual(["Command finder"])],
  ["Alt+=", {key: "=", altKey: true, code: "Equal"}, host => expect(host.session.snapshot().editing?.input).toBe("=SUM(B2:B3)")],
  ["Ctrl+F", {key: "f", ctrlKey: true}, () => expect(dialogNames()).toEqual(["Find"])],
  ["Ctrl+H", {key: "h", ctrlKey: true}, () => expect(dialogNames()).toEqual(["Replace"])],
  ["Ctrl+G", {key: "g", ctrlKey: true}, () => expect(dialogNames()).toEqual(["Go to"])],
  ["F5", {key: "F5"}, () => expect(dialogNames()).toEqual(["Go to"])],
  ["Ctrl+K", {key: "k", ctrlKey: true}, () => expect(dialogNames()).toEqual(["Insert link"])],
  ["Ctrl+T", {key: "t", ctrlKey: true}, () => expect(dialogNames()).toEqual(["Create table"])],
];
it.each(shortcuts)("keeps the %s shortcut with the overflow closed", async (_name, key, check) => {
  const host = await mount(session => {if (key.code === "Equal") session.goTo("B4");});
  try {
    const picks: string[] = [];
    vi.spyOn(within(host.view.container).getByTestId("workbook-open-file"), "click").mockImplementation(() => {picks.push(window.event?.type ?? "");});
    const grid = within(host.view.container).getByTestId("workbook-grid");
    act(() => grid.focus());
    expect(dialogNames()).toEqual([]);
    fireEvent.keyDown(grid, key);
    await check(host, picks);
  } finally {await host.dispose();}
});

/** Every control the toolbar overflow used to hold, the menu location now holding it and its command id. */
type InventoryEntry = [control: string, location: string, commandId: string, setup?: (session: WorkbookSession) => Promise<unknown> | unknown];
const protect = (session: WorkbookSession) => session.execute({kind: "sheet.protect", sheetId, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
const copy = (session: WorkbookSession) => {session.copySelection(); session.goTo("D5");};
const shiftChecked = (session: WorkbookSession) => {session.goTo("A2"); return session.requestCellShiftAvailability();};
const rowsSelected = (session: WorkbookSession) => session.goTo("A2:J3"), columnsSelected = (session: WorkbookSession) => session.goTo("A1:A20");
const grouped = (axis: "row" | "column") => async (session: WorkbookSession) => {
  if (axis === "row") rowsSelected(session); else columnsSelected(session);
  await session.execute({kind: "session.groupSelection", axis, operation: "group"});
};
const hidden = (axis: "row" | "column") => async (session: WorkbookSession) => {
  if (axis === "row") session.goTo("A2:J2"); else session.goTo("B1:B20");
  await session.execute({kind: "session.setSelectedAxisVisibility", axis, operation: "hide"});
  session.goTo(axis === "row" ? "A1:J3" : "A1:C20");
};
const inventory: InventoryEntry[] = [
  ["Workbooks", "File", "file-workbooks"],
  ["New workbook", "File", "file-new-workbook"],
  ["Open workbook", "File", "file-open-workbook"],
  // Save as… replaced Save a copy, Download XLSX and Export CSV/TSV (their commands stay in the command finder).
  ["Save a copy, Download XLSX, CSV/TSV menu: Export CSV and Export TSV", "File", "file-save-as"],
  ["CSV/TSV menu: Import", "File", "file-import-delimited"],
  ["Print settings", "File", "print"],
  ["Protect sheet", "Format > Protection", "protect-sheet"],
  ["Unprotect sheet", "Format > Protection", "unprotect-sheet", protect],
  ["Cell locking", "Format > Protection", "cell-locking"],
  ["View options: Normal", "View > View mode", "view-normal"],
  ["View options: Page layout", "View > View mode", "view-page-layout"],
  ["View options: Page break preview", "View > View mode", "view-page-break-preview"],
  ["View options: Formula bar", "View > Show", "view-formula-bar"],
  ["View options: Show formulas", "View > Show", "view-formulas"],
  ["View options: Headings", "View > Show", "view-headings"],
  ["View options: Split horizontally", "View > Split", "split-horizontally"],
  ["View options: Split vertically", "View > Split", "split-vertically"],
  ["View options: Zoom in", "View > Zoom", "zoom-in"],
  ["View options: Zoom out", "View > Zoom", "zoom-out"],
  ["Replace", "Edit > Find and select", "replace"],
  ["Go to", "Edit > Find and select", "go-to"],
  ["Named range manager", "Data", "named-range-manager"],
  ["Insert link", "Insert", "insert-hyperlink"],
  ["Open link", "Insert", "activate-hyperlink", session => session.execute({kind: "cells.annotate", sheetId,
    writes: [{row: 0, col: 0, hyperlink: {kind: "external", target: "https://example.com"}}]}).then(() => session.goTo("A1"))],
  ["Data validation", "Data", "data-validation"],
  ["PivotTable fields", "Insert", "pivot-field-list", async session => {
    await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 5, col: 5},
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["name", "value"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["name"], columnFieldIds: [], filters: [], measures: [{id: "value", sourceFieldId: "value", caption: "Value", summarizeBy: "sum"}]}});
    session.goTo("F6");
  }],
  ["Insert chart (hidden button)", "Insert", "insert-chart"],
  ["Duplicate object", "Edit", "duplicate-object", async session => {
    await session.execute({kind: "image.create", definition: {sheetId, name: "Logo", zIndex: 1,
      anchor: {cell: {row: 2, col: 2}, offsetX: 0, offsetY: 0, width: 120, height: 80}, image: {contentType: "image/png", data: "AQ=="}}});
    session.selectSheetObject("object-1");
  }],
  ["Fill down", "Edit > Fill", "fill-down"],
  ["Fill right", "Edit > Fill", "fill-right"],
  ["Fill up", "Edit > Fill", "fill-up"],
  ["Fill left", "Edit > Fill", "fill-left"],
  ["Fill series…", "Edit > Fill", "fill-series"],
  ["Border options", "Format", "border-style-options"],
  ["Text and cell style", "Format", "text-style-options"],
  ["Paste special: Values", "Edit > Paste special", "paste-special-values", copy],
  ["Paste special: Formulas", "Edit > Paste special", "paste-special-formula", copy],
  ["Paste special: Formats", "Edit > Paste special", "paste-special-formats", copy],
  ["Paste special: Validation", "Edit > Paste special", "paste-special-validation", copy],
  ["Paste special: Column widths", "Edit > Paste special", "paste-special-column-width", copy],
  ["Paste special…", "Edit > Paste special", "paste-special", copy],
  ["Cells: Insert, shift down", "Insert > Cells", "insert-cells-shift-down", shiftChecked],
  ["Cells: Insert, shift right", "Insert > Cells", "insert-cells-shift-right", shiftChecked],
  ["Cells: Delete, shift up", "Edit > Delete", "delete-cells-shift-up", shiftChecked],
  ["Cells: Delete, shift left", "Edit > Delete", "delete-cells-shift-left", shiftChecked],
  ["Rows: Insert above", "Insert > Rows", "insert-rows-above", rowsSelected],
  ["Rows: Insert below", "Insert > Rows", "insert-rows-below", rowsSelected],
  ["Rows: Delete", "Edit > Delete", "delete-rows", rowsSelected],
  ["Rows: Hide", "Format > Hide and unhide", "hide-rows", rowsSelected],
  ["Rows: Show hidden", "Format > Hide and unhide", "show-rows", hidden("row")],
  ["Rows: Group", "Data > Group and outline", "group-rows", rowsSelected],
  ["Rows: Ungroup", "Data > Group and outline", "ungroup-rows", grouped("row")],
  ["Columns: Insert left", "Insert > Columns", "insert-columns-left", columnsSelected],
  ["Columns: Insert right", "Insert > Columns", "insert-columns-right", columnsSelected],
  ["Columns: Delete", "Edit > Delete", "delete-columns", columnsSelected],
  ["Columns: Hide", "Format > Hide and unhide", "hide-columns", columnsSelected],
  ["Columns: Show hidden", "Format > Hide and unhide", "show-columns", hidden("column")],
  ["Columns: Group", "Data > Group and outline", "group-columns", columnsSelected],
  ["Columns: Ungroup", "Data > Group and outline", "ungroup-columns", grouped("column")],
  ["Row outline (levels and groups)", "Data > Group and outline", "outline-rows", grouped("row")],
  ["Column outline (levels and groups)", "Data > Group and outline", "outline-columns", grouped("column")],
  ["Merge cells", "Format > Merge cells", "merge-all", session => session.goTo("D1:E2")],
  ["Split merged cells", "Format > Merge cells", "split-cells", async session => {
    session.goTo("D1:E2"); await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 3}, end: {row: 1, col: 4}}, mode: "all", coveredContent: "discard"});
  }],
  ["Merge options: Horizontally", "Format > Merge cells", "merge-horizontal", session => session.goTo("D1:E2")],
  ["Merge options: Vertically", "Format > Merge cells", "merge-vertical", session => session.goTo("D1:E2")],
  ["Clear: Content", "Edit > Clear", "clear-content"],
  ["Clear: Formatting", "Edit > Clear", "clear-formatting"],
  ["Clear: All", "Edit > Clear", "clear-all"],
  ["Table design panel", "Data > Table", "table-options", async session => {await session.createTableFromReference("A1:B3", true); session.goTo("A2");}],
  ["Freeze panes", "View > Freeze", "view-freeze-panes", session => session.goTo("B2")],
  ["Freeze top row", "View > Freeze", "view-freeze-top-row"],
  ["Freeze first column", "View > Freeze", "view-freeze-first-column"],
  ["Unfreeze panes", "View > Freeze", "view-unfreeze", session => session.execute({kind: "sheet.setFreeze", sheetId, rows: 1, cols: 0})],
  ["Gridlines", "View > Show", "view-gridlines"],
];
it("pins the inventory of former overflow controls", () => {
  expect(inventory).toHaveLength(74);
  expect(new Set(inventory.map(([, , id]) => id)).size).toBe(74);
});
it.each(inventory)("reaches the former overflow control %s from %s as an enabled menu command", async (_control, location, commandId, setup) => {
  const host = await mount(setup);
  try {
    const item = appMenuItem(host.view.container, commandId) as HTMLButtonElement;
    expect(item.disabled).toBe(false);
    const [category, ...submenus] = location.split(" > ");
    const menuBar = within(host.view.container).getByRole("menubar");
    expect(menuBar.querySelector('[aria-expanded="true"]')?.textContent).toBe(category);
    const menu = item.closest<HTMLElement>('[role="menu"]')!;
    if (submenus.length) expect(within(document.body).getByRole("menuitem", {name: submenus[submenus.length - 1]!, expanded: true})).toBeTruthy();
    expect(menu.getAttribute("aria-label")).toBe(submenus.length ? submenus[submenus.length - 1] : category);
  } finally {await host.dispose();}
});

it("opens Border options from the Format menu below the toolbar and returns focus to the grid on Escape", async () => {
  const host = await mount(async session => {await session.applyBorderPreset("outer");});
  try {
    const before = host.session.snapshot();
    runAppMenuCommand(host.view.container, "border-style-options");
    const dialog = within(document.body).getByRole("dialog", {name: "Border options"});
    fireEvent.change(within(dialog).getByRole("combobox", {name: "Border thickness"}), {target: {value: "double"}});
    expect(host.session.snapshot().borderStyle).toMatchObject({width: 3, lineStyle: "double"});
    expect(host.session.snapshot().workbook).toBe(before.workbook);
    fireEvent.keyDown(within(dialog).getByRole("combobox", {name: "Border thickness"}), {key: "Escape"});
    expect(within(document.body).queryByRole("dialog", {name: "Border options"})).toBeNull();
    await waitFor(() => expect(document.activeElement).toBe(within(host.view.container).getByTestId("workbook-grid")));
  } finally {await host.dispose();}
});

it("applies a typed fill color from Format > Text and cell style and closes it", async () => {
  const host = await mount();
  try {
    runAppMenuCommand(host.view.container, "text-style-options");
    const dialog = within(document.body).getByRole("dialog", {name: "Text and cell style"});
    expect(within(dialog).queryByRole("textbox", {name: "Font size"})).toBeNull();
    fireEvent.change(within(dialog).getByRole("textbox", {name: "Background color"}), {target: {value: "#ff0000"}});
    fireEvent.click(within(dialog).getByRole("button", {name: "Apply: Background color"}));
    await waitFor(() => expect(host.session.snapshot().workbook.cell(sheetId, {row: 2, col: 1})?.format?.bgColor).toBe("#ff0000"));
    await waitFor(() => expect(within(document.body).queryByRole("dialog", {name: "Text and cell style"})).toBeNull());
    expect(host.session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.format?.bgColor).toBe("#ff0000");
    await act(async () => {await host.session.undo();});
    expect(host.session.snapshot().workbook.cell(sheetId, {row: 2, col: 1})?.format?.bgColor).toBeUndefined();
  } finally {await host.dispose();}
});

it.each([
  ["row", "rows", "2:3", "1:4", "hiddenRows", "rowGroups", "Row outline", "Collapse rows 2–3", "Show row outline level 2"],
  ["column", "columns", "B:C", "A:D", "hiddenColumns", "columnGroups", "Column outline", "Collapse columns B–C", "Show column outline level 2"],
] as const)("hides, shows, groups and outlines %ss from the Format and Data menus",
  async (_axis, noun, selected, around, hiddenField, groupField, outlineName, collapse, level) => {
  const host = await mount(session => {session.goTo(selected);});
  try {
    const sheet = () => host.session.snapshot().workbook.sheet(sheetId);
    runAppMenuCommand(host.view.container, `hide-${noun}`); await settle();
    await waitFor(() => expect(sheet()[hiddenField]).toEqual({1: true, 2: true}));
    act(() => {host.session.goTo(around);});
    runAppMenuCommand(host.view.container, `show-${noun}`); await settle();
    await waitFor(() => expect(sheet()[hiddenField]).toEqual({}));
    act(() => {host.session.goTo(selected);});
    runAppMenuCommand(host.view.container, `group-${noun}`); await settle();
    await waitFor(() => expect(sheet()[groupField]).toMatchObject([{start: 1, end: 2, collapsed: false}]));
    runAppMenuCommand(host.view.container, `outline-${noun}`); await settle();
    const outline = within(document.body).getByRole("dialog", {name: outlineName});
    fireEvent.click(within(outline).getByRole("button", {name: collapse}));
    await waitFor(() => expect(sheet()[groupField][0]?.collapsed).toBe(true));
    expect(within(document.body).queryByRole("dialog", {name: outlineName})).toBeNull();
    await waitFor(() => expect(document.activeElement).toBe(within(host.view.container).getByTestId("workbook-grid")));
    runAppMenuCommand(host.view.container, `outline-${noun}`); await settle();
    fireEvent.click(within(within(document.body).getByRole("dialog", {name: outlineName})).getByRole("button", {name: level}));
    await waitFor(() => expect(sheet()[groupField][0]?.collapsed).toBe(false));
    // Paste, hide, show, group, collapse and the level: one undo entry each.
    expect(host.session.snapshot().history.undoDepth).toBe(6);
    act(() => {host.session.goTo(selected);});
    runAppMenuCommand(host.view.container, `ungroup-${noun}`); await settle();
    await waitFor(() => expect(sheet()[groupField]).toEqual([]));
    // Without groups the outline command is unavailable and its popover is gone.
    expect((appMenuItem(host.view.container, `outline-${noun}`) as HTMLButtonElement).disabled).toBe(true);
    expect(document.querySelector(`[data-testid^="workbook-outline-popover-"]`)).toBeNull();
  } finally {await host.dispose();}
});

it("checks cell shifts when the menu opens and keeps them disabled when planning fails", async () => {
  const original = runtimeApi.createWorkbookRuntime, checks = vi.fn();
  vi.spyOn(runtimeApi, "createWorkbookRuntime").mockImplementation((...args) => {
    const runtime = original(...args);
    return {...runtime, checkCellShift: query => {checks(query);
      return Promise.resolve({status: "unavailable" as const, revision: runtime.snapshot().revision, code: "cellShiftPlanningFailed", message: "allocation failed"});}};
  });
  const host = await mount(session => {session.goTo("A2");});
  try {
    const before = host.session.snapshot().workbook;
    expect(checks).not.toHaveBeenCalled();
    appMenuItem(host.view.container, "insert-cells-shift-down");
    await waitFor(() => expect(checks).toHaveBeenCalled());
    for (const id of ["insert-cells-shift-down", "insert-cells-shift-right"])
      await waitFor(() => expect((document.querySelector(`[data-command-id="${id}"]`) as HTMLButtonElement).disabled).toBe(true));
    expect(host.session.snapshot().workbook).toBe(before);
  } finally {await host.dispose();}
});

it("clears content and formatting independently from Edit > Clear and restores both through undo", async () => {
  const host = await mount(async session => {session.goTo("A1:B1"); await session.formatSelection({bold: true, bgColor: "#ffff00"});});
  try {
    const cell = () => host.session.snapshot().workbook.cell(sheetId, {row: 0, col: 1});
    runAppMenuCommand(host.view.container, "clear-content"); await settle();
    await waitFor(() => expect(cell()?.input).toBe(""));
    expect(cell()?.format?.bold).toBe(true);
    await act(async () => {await host.session.undo();});
    runAppMenuCommand(host.view.container, "clear-formatting"); await settle();
    await waitFor(() => expect(cell()?.format).toBeUndefined());
    expect(cell()?.input).toBe("Value");
    await act(async () => {await host.session.undo();});
    expect(cell()?.format?.bgColor).toBe("#ffff00");
    runAppMenuCommand(host.view.container, "clear-all"); await settle();
    await waitFor(() => expect(cell()).toBeUndefined());
  } finally {await host.dispose();}
});

it("keeps Table options bound to its table when the selection moves to another table", async () => {
  const host = await mount(async session => {
    await session.createTableFromReference("A1:B3", true);
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 4, input: "Item"}, {row: 1, col: 4, input: "X"}]});
    await session.createTableFromReference("E1:E2", true);
    session.goTo("A2");
  });
  try {
    const target = () => within(host.view.getByTestId("workbook-table-design-panel")).getByTestId("panel-target").textContent;
    runAppMenuCommand(host.view.container, "table-options"); await settle();
    expect(target()).toBe("Table1 · Sheet1 · A1:B3");
    act(() => {host.session.goTo("E2");});
    expect(target()).toBe("Table1 · Sheet1 · A1:B3");
    // Running the command again over the other table rebinds the panel explicitly.
    runAppMenuCommand(host.view.container, "table-options"); await settle();
    expect(target()).toBe("Table2 · Sheet1 · E1:E2");
  } finally {await host.dispose();}
});

it("takes the popover commands' availability from the session: a protected sheet disables them in the menu and finder", async () => {
  const host = await mount(async session => {
    await session.createTableFromReference("A1:B3", true);
    session.goTo("A2:J3"); await session.execute({kind: "session.groupSelection", axis: "row", operation: "group"});
    session.goTo("A2");
    await protect(session);
  });
  const ids = ["table-options", "outline-rows", "border-style-options", "text-style-options"];
  const states = () => ids.map(id => {
    const disabled = (appMenuItem(host.view.container, id) as HTMLButtonElement).disabled;
    fireEvent.click(host.view.container.querySelector<HTMLElement>('[aria-controls^="app-menu-"][aria-expanded="true"]')!);
    return disabled;
  });
  const finder = (query: string) => {
    fireEvent.keyDown(within(host.view.container).getByTestId("workbook-grid"), {key: "/", altKey: true});
    const dialog = within(document.body).getByRole("dialog", {name: "Command finder"});
    fireEvent.change(within(dialog).getByTestId("command-finder-input"), {target: {value: query}});
    const option = within(dialog).getAllByRole("option").find(item => item.textContent?.startsWith(query))!;
    const disabled = option.getAttribute("aria-disabled") === "true" || (option as HTMLButtonElement).disabled;
    fireEvent.keyDown(within(dialog).getByTestId("command-finder-input"), {key: "Escape"});
    return disabled;
  };
  try {
    expect(states()).toEqual([true, true, true, true]);
    expect(finder("Table options")).toBe(true);
    await act(async () => {await host.session.undo();});
    expect(host.session.snapshot().workbook.sheet(sheetId).protection).toBeUndefined();
    expect(states()).toEqual([false, false, false, false]);
    expect(finder("Table options")).toBe(false);
  } finally {await host.dispose();}
});

it("drops a chart insertion that settles after the workspace switched sessions, and inserts in the new one", async () => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const first = createWorkbookSession({rows: 20, cols: 10}, () => {}), second = createWorkbookSession({rows: 20, cols: 10}, () => {});
  for (const session of [first, second]) {await session.pasteText("Name\tValue\nA\t10\nB\t20"); session.goTo("A1:B3");}
  let release!: () => void;
  const gate = new Promise<void>(resolve => {release = resolve;});
  const delayed = {...first, execute: async () => {await gate; return {status: "rejected" as const, code: "stale", message: "Old insertion failed"};}};
  const controllers = [new WorkbookInteractionController(first, () => {}), new WorkbookInteractionController(second, () => {})];
  const onError = vi.fn();
  const workspace = (session: WorkbookSession, controller: WorkbookInteractionController) => <WorkbookWorkspace session={session} controller={controller}
    displayLanguage="en" onError={onError} viewport={{width: 800, height: 400, scrollLeft: 0, scrollTop: 0}} />;
  const view = render(workspace(delayed, controllers[0]!));
  try {
    runAppMenuCommand(view.container, "insert-chart");
    view.rerender(workspace(second, controllers[1]!));
    await act(async () => {release(); await gate; await Promise.resolve();});
    await settle();
    expect(within(view.container).queryByText("Old insertion failed")).toBeNull();
    expect(onError).not.toHaveBeenCalled();
    runAppMenuCommand(view.container, "insert-chart");
    await waitFor(() => expect(second.snapshot().workbook.document().sheetObjects["object-1"]?.chart).toBeDefined());
    expect(first.snapshot().workbook.document().sheetObjects["object-1"]).toBeUndefined();
  } finally {await act(async () => {view.unmount(); for (const controller of controllers) controller.dispose(); first.dispose(); second.dispose();});}
});

it.each(["values", "formula", "formats", "validation", "column-width"] as const)("pastes copied %s from Edit > Paste special without a dialog", async mode => {
  const host = await mount(async session => {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "3"}, {row: 0, col: 1, input: "=A1*2"}]});
    session.goTo("A1:B1"); session.copySelection(); session.goTo("C4");
  });
  try {
    const before = host.session.snapshot().history.undoDepth;
    runAppMenuCommand(host.view.container, `paste-special-${mode}`); await settle();
    // Values and formulas change the target; the other modes copy nothing new here and must not be rejected.
    if (mode === "values" || mode === "formula") await waitFor(() => expect(host.session.snapshot().history.undoDepth).toBe(before + 1));
    expect(within(host.view.container).queryByRole("alert")).toBeNull();
    expect(dialogNames()).toEqual([]);
    await waitFor(() => expect(document.activeElement).toBe(within(host.view.container).getByTestId("workbook-grid")));
    if (mode === "values") expect(host.session.snapshot().workbook.cell(sheetId, {row: 3, col: 3})?.input).toBe("6");
    if (mode === "formula") expect(host.session.snapshot().workbook.cell(sheetId, {row: 3, col: 3})?.input).toBe("=C4*2");
  } finally {await host.dispose();}
});

it("shows a rejected quick paste and pastes once the target is valid", async () => {
  const host = await mount(async session => {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "3"}, {row: 0, col: 1, input: "=A1*2"}]});
    await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 3, col: 2}, end: {row: 3, col: 3}}, mode: "all", coveredContent: "discard"});
    session.goTo("A1:B1"); session.copySelection(); session.goTo("C4");
  });
  try {
    const before = host.session.snapshot().workbook;
    runAppMenuCommand(host.view.container, "paste-special-values"); await settle();
    await waitFor(() => expect(within(host.view.container).getByRole("alert").textContent).toContain("merged"));
    expect(host.session.snapshot().workbook).toBe(before);
    act(() => {host.session.goTo("E6");});
    runAppMenuCommand(host.view.container, "paste-special-values"); await settle();
    await waitFor(() => expect(host.session.snapshot().workbook.cell(sheetId, {row: 5, col: 5})?.input).toBe("6"));
    expect(within(host.view.container).queryByRole("alert")).toBeNull();
  } finally {await host.dispose();}
});

it.each([[true, 600], [false, 40]] as const)("anchors Border options to the toolbar Borders control when it is visible (%s), else to the Format menu", async (visible, left) => {
  const host = await mount();
  try {
    const rect = (x: number) => ({left: x, right: x + 30, top: 70, bottom: 96, width: 30, height: 26, x, y: 70, toJSON() {}}) as DOMRect;
    const borders = within(host.view.container).getByTestId("workbook-toolbar-borders");
    const format = host.view.container.querySelector<HTMLElement>('[aria-controls="app-menu-format"]')!;
    vi.spyOn(borders, "getClientRects").mockReturnValue((visible ? [rect(left)] : []) as unknown as DOMRectList);
    vi.spyOn(borders, "getBoundingClientRect").mockReturnValue(rect(600));
    vi.spyOn(format, "getBoundingClientRect").mockReturnValue(rect(40));
    runAppMenuCommand(host.view.container, "border-style-options"); await settle();
    const surface = within(document.body).getByRole("dialog", {name: "Border options"});
    await waitFor(() => expect(surface.style.left).toBe(`${left}px`));
    // The panel names itself and closes from its header, returning focus to the grid.
    expect(within(surface).getByRole("heading", {name: "Border options"})).toBeTruthy();
    fireEvent.click(within(surface).getByRole("button", {name: "Close"}));
    expect(within(document.body).queryByRole("dialog", {name: "Border options"})).toBeNull();
    await waitFor(() => expect(document.activeElement).toBe(within(host.view.container).getByTestId("workbook-grid")));
  } finally {await host.dispose();}
});

it.each([["zoom-in", 110], ["zoom-out", 90]] as const)("commits %s from the menu with the overflow closed and history preserved", async (id, percent) => {
  const host = await mount();
  try {
    const before = host.session.snapshot();
    runAppMenuCommand(host.view.container, id); await settle();
    expect(host.session.snapshot().workbook.sheet(sheetId).zoom).toBe(percent);
    expect(host.session.snapshot().workbook.revision).toBe(before.workbook.revision + 1);
    expect(host.session.snapshot().history).toEqual(before.history);
    expect(within(host.view.getByTestId("status-bar")).getByRole("button", {name: "Reset zoom to 100%"}).textContent).toBe(`${percent}%`);
  } finally {await host.dispose();}
});
