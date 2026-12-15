// @vitest-environment jsdom
// Range fields in creation modals (docs/ui-shell.md, "Which surface a task gets"): each is a ReferenceField on the
// session's pick API, and while it picks the modal collapses to a strip showing only that field (surface state's
// collapsed modal mode): no backdrop, no Tab trap, the grid usable. Enter commits the pick and Escape cancels it; both
// restore the full modal with its draft.
import {act, cleanup, fireEvent, render, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/session", () => {throw new Error("Modal reference fields must use the current session entry point.");});
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {WorkbookCreatePivotDialog} from "../WorkbookCreatePivotDialog";
import {WorkbookTextToColumnsDialog} from "../WorkbookTextToColumnsDialog";
import {announceReferencePickGesture} from "../controls/use-reference-pick-field";
import {runAppMenuCommand} from "./workbook-toolbar-test-helpers";

const sessions: WorkbookSession[] = [];
afterEach(() => {cleanup(); vi.restoreAllMocks(); for (const session of sessions.splice(0)) session.dispose();});
const nextFrame = () => act(() => new Promise<void>(done => requestAnimationFrame(() => done())));
const range = (top: number, left: number, bottom: number, right: number) => ({start: {row: top, col: left}, end: {row: bottom, col: right}});
const select = (session: WorkbookSession, sheetId: string, cells: ReturnType<typeof range>) =>
  act(() => session.select(sheetId, {activeCell: cells.start, ranges: [cells]}));
const prior = {activeCell: {row: 1, col: 1}, ranges: [range(1, 1, 1, 1)]};
const key = (name: string, target: Element = document.body) => fireEvent.keyDown(target, {key: name});

/** Sheet1 holds Product/Qty rows in A1:B3; "Data 2" holds Region/Units/Sales rows in A1:C3. B2 is selected. */
async function workbook() {
  const session = createWorkbookSession({rows: 30, cols: 12}, () => {});
  sessions.push(session);
  await session.pasteText("Product\tQty\nTea\t3\nCoffee\t5");
  await session.createSheet("Data 2");
  session.select("sheet-2", {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 0, 0)]});
  await session.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30");
  session.select("sheet-1", prior);
  return session;
}

function workspace(session: WorkbookSession) {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, name) {return Reflect.get(target, name) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const controller = new WorkbookInteractionController(session, () => {});
  const view = render(<WorkbookWorkspace session={session} controller={controller} onError={() => {}} viewport={{width: 800, height: 500, scrollLeft: 0, scrollTop: 0}} />);
  return {view, grid: view.getByTestId("workbook-grid"), dispose: () => {view.unmount(); controller.dispose();}};
}
async function openCreateTable(view: ReturnType<typeof render>, grid: HTMLElement) {
  fireEvent.keyDown(grid, {key: "t", ctrlKey: true});
  const dialog = view.getByRole("dialog", {name: "Create table"});
  await nextFrame();
  return {dialog, input: within(dialog).getByTestId("workbook-create-table-range") as HTMLInputElement};
}

it("Create table: a grid gesture with the range field focused picks; the strip keeps only the field; Escape cancels, a second Escape closes", async () => {
  const session = await workbook(), {view, grid, dispose} = workspace(session);
  try {
    const {dialog, input} = await openCreateTable(view, grid);
    expect(document.activeElement).toBe(input);
    expect(input.value).toBe("=$A$1:$B$3");
    // A draft in another control survives the collapse.
    fireEvent.click(within(dialog).getByRole("checkbox", {name: "My table has headers"}));
    input.focus();
    // Focus-to-pick: the grid's hit test announces a cell gesture, then the selection moves.
    act(() => announceReferencePickGesture(grid));
    select(session, "sheet-1", range(3, 3, 4, 4));
    expect(session.snapshot().referencePick).toMatchObject({targetId: "createTable:range", sheetPolicy: "owner", prior: {selection: prior}});
    expect(view.getByRole("dialog", {name: "Create table"})).toBe(dialog);
    expect(dialog.getAttribute("data-collapsed")).toBe("true");
    expect(dialog.hasAttribute("aria-modal")).toBe(false);
    expect((dialog.parentElement as HTMLElement).className).not.toContain("bg-backdrop");
    // The strip shows only the picking field: no checkbox, no OK or Cancel.
    expect(within(dialog).queryByRole("checkbox")).toBeNull();
    expect(within(dialog).queryByRole("button", {name: "OK"})).toBeNull();
    expect(within(dialog).queryByRole("button", {name: "Cancel"})).toBeNull();
    expect(within(dialog).getByTestId("workbook-create-table-range")).toBe(input);
    expect(input.value).toBe("=$D$4:$E$5");
    // No Tab trap while collapsed.
    expect(key("Tab", input)).toBe(true);
    // Escape cancels only the pick: selection and draft restored, focus back on the field.
    key("Escape", grid);
    expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
    expect(view.getByRole("dialog", {name: "Create table"})).toBe(dialog);
    expect(dialog.hasAttribute("data-collapsed")).toBe(false);
    expect(dialog.getAttribute("aria-modal")).toBe("true");
    expect(input.value).toBe("=$A$1:$B$3");
    expect((within(dialog).getByRole("checkbox", {name: "My table has headers"}) as HTMLInputElement).checked).toBe(false);
    await nextFrame();
    expect(document.activeElement).toBe(input);
    // The second Escape closes the modal, and focus returns to the grid it was opened from.
    key("Escape", input);
    expect(view.queryByRole("dialog")).toBeNull();
    await nextFrame();
    expect(document.activeElement).toBe(grid);
    expect(Object.keys(session.snapshot().workbook.tables)).toEqual([]);
  } finally {dispose();}
});

it("Create table: with the range field focused, a table filter button stands down (no menu, no pick)", async () => {
  const session = await workbook();
  expect((await session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 2, col: 1}})).status).toBe("committed");
  session.select("sheet-1", {activeCell: {row: 5, col: 5}, ranges: [range(5, 5, 5, 5)]});
  const rect = HTMLElement.prototype.getBoundingClientRect;
  vi.spyOn(HTMLElement.prototype, "getBoundingClientRect").mockImplementation(function (this: HTMLElement) {
    return this.dataset.testid === "workbook-grid-host" ? {left: 0, top: 100, right: 800, bottom: 600, width: 800, height: 500, x: 0, y: 100, toJSON: () => ({})} as DOMRect : rect.call(this);
  });
  const {view, grid, dispose} = workspace(session);
  try {
    const {dialog, input} = await openCreateTable(view, grid);
    act(() => input.focus());
    expect(view.getByTestId("workbook-grid-host").hasAttribute("data-pick-only")).toBe(true);
    const filter = view.getByTestId("workbook-table-filter-0");
    fireEvent.pointerDown(filter, {button: 0}); fireEvent.mouseDown(filter); fireEvent.click(filter);
    expect(view.queryByTestId("workbook-table-filter-menu")).toBeNull();
    expect(session.snapshot().referencePick).toBeNull();
    expect(document.activeElement).toBe(input);
    expect(dialog.hasAttribute("data-collapsed")).toBe(false);
    // Closing the dialog gives the grid its controls back.
    key("Escape", input);
    expect(view.getByTestId("workbook-grid-host").hasAttribute("data-pick-only")).toBe(false);
    fireEvent.click(view.getByTestId("workbook-table-filter-0"));
    expect(view.getByTestId("workbook-table-filter-menu")).toBeTruthy();
  } finally {dispose();}
});

it("Create table: the pick button picks and Enter commits into the draft; OK creates the picked table", async () => {
  const session = await workbook(), {view, grid, dispose} = workspace(session);
  try {
    const {dialog, input} = await openCreateTable(view, grid);
    fireEvent.click(within(dialog).getByTestId("workbook-create-table-range-pick"));
    select(session, "sheet-1", range(0, 0, 1, 1));
    expect(dialog.getAttribute("data-collapsed")).toBe("true");
    key("Enter", grid);
    expect(session.snapshot()).toMatchObject({selection: prior, referencePick: null});
    expect(dialog.hasAttribute("data-collapsed")).toBe(false);
    expect(input.value).toBe("=$A$1:$B$2");
    await nextFrame();
    expect(document.activeElement).toBe(input);
    await act(async () => {fireEvent.click(within(dialog).getByRole("button", {name: "OK"}));});
    await vi.waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
    expect(Object.values(session.snapshot().workbook.tables).map(table => table.range)).toEqual([range(0, 0, 1, 1)]);
  } finally {dispose();}
});

it("Create table: a pick on another sheet is rejected inline and keeps picking (owner sheet only)", async () => {
  const session = await workbook(), {view, grid, dispose} = workspace(session);
  try {
    const {dialog, input} = await openCreateTable(view, grid);
    fireEvent.click(within(dialog).getByTestId("workbook-create-table-range-pick"));
    select(session, "sheet-2", range(0, 0, 2, 2));
    expect(within(dialog).getByRole("alert").textContent).toBe("Select cells on this field’s own sheet.");
    key("Enter", grid);
    expect(session.snapshot().referencePick).toMatchObject({targetId: "createTable:range"});
    expect(dialog.getAttribute("data-collapsed")).toBe("true");
    key("Escape", grid);
    expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
    expect(input.value).toBe("=$A$1:$B$3");
    expect(view.getByRole("dialog", {name: "Create table"})).toBe(dialog);
  } finally {dispose();}
});

it("the named-range manager picks Refers to from the grid in its panel, with no modal to collapse", async () => {
  const session = await workbook(), {view, grid, dispose} = workspace(session);
  try {
    runAppMenuCommand(view.container, "named-range-manager");
    const panel = await view.findByRole("complementary", {name: "Named range manager"});
    const reference = () => within(panel).getByTestId("named-range-reference") as HTMLInputElement;
    const before = reference().value;
    fireEvent.click(within(panel).getByTestId("named-range-reference-pick"));
    select(session, "sheet-1", range(0, 0, 1, 0));
    expect(view.queryAllByRole("dialog")).toHaveLength(0);
    expect(reference().getAttribute("data-picking")).toBe("true");
    expect(reference().value).toBe("='Sheet1'!$A$1:$A$2");
    key("Escape", grid);
    expect(session.snapshot()).toMatchObject({selection: prior, referencePick: null});
    expect(reference().value).toBe(before);
    expect(view.getByRole("complementary", {name: "Named range manager"})).toBe(panel);
  } finally {dispose();}
});

it("data validation picks from the grid in its panel, with no modal to collapse", async () => {
  const session = await workbook(), {view, grid, dispose} = workspace(session);
  try {
    runAppMenuCommand(view.container, "data-validation");
    const panel = await view.findByRole("complementary", {name: "Data validation"});
    fireEvent.change(within(panel).getByTestId("data-validation-source-kind"), {target: {value: "range"}});
    fireEvent.click(within(panel).getByTestId("data-validation-source-range-pick"));
    select(session, "sheet-1", range(0, 0, 1, 0));
    expect(view.queryAllByRole("dialog")).toHaveLength(0);
    expect(within(panel).getByTestId("data-validation-source-range").getAttribute("data-picking")).toBe("true");
    key("Escape", grid);
    expect(session.snapshot()).toMatchObject({selection: prior, referencePick: null});
    expect(view.getByRole("complementary", {name: "Data validation"})).toBe(panel);
  } finally {dispose();}
});

function createPivot(session: WorkbookSession) {
  const onClose = vi.fn();
  const view = render(<WorkbookCreatePivotDialog session={session} displayLanguage="en" onClose={onClose} returnFocusToGrid={() => {}} />);
  return {view, onClose};
}

it("Create PivotTable source: Escape cancels and restores, Enter commits a source on another sheet, and Create uses it", async () => {
  const session = await workbook(), {view, onClose} = createPivot(session);
  const dialog = await view.findByRole("dialog", {name: "Create PivotTable"});
  const source = () => within(dialog).getByTestId("workbook-pivot-insert-source") as HTMLInputElement;
  expect(source().value).toBe("'Sheet1'!A1:B3");
  fireEvent.click(within(dialog).getByTestId("workbook-pivot-insert-source-pick"));
  select(session, "sheet-2", range(0, 0, 2, 2));
  expect(dialog.getAttribute("data-collapsed")).toBe("true");
  expect(source().value).toBe("'Data 2'!A1:C3");
  // The strip holds only the source field.
  expect(within(dialog).queryByRole("combobox", {name: "Destination"})).toBeNull();
  expect(within(dialog).queryByRole("button", {name: "Create"})).toBeNull();
  expect(within(dialog).queryByTestId("workbook-pivot-insert-anchor")).toBeNull();
  key("Escape");
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
  expect(dialog.hasAttribute("data-collapsed")).toBe(false);
  expect(source().value).toBe("'Sheet1'!A1:B3");
  fireEvent.click(within(dialog).getByTestId("workbook-pivot-insert-source-pick"));
  select(session, "sheet-2", range(0, 0, 2, 2));
  key("Enter");
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
  expect(source().value).toBe("'Data 2'!A1:C3");
  expect(view.getByRole("dialog", {name: "Create PivotTable"})).toBe(dialog);
  await act(async () => {fireEvent.click(within(dialog).getByRole("button", {name: "Create"}));});
  await vi.waitFor(() => expect(onClose).toHaveBeenCalledTimes(1));
  const report = session.snapshot().workbook.pivotReports()[0]!;
  expect(session.snapshot().workbook.pivotEditor(report.id)!.source).toMatchObject({kind: "range", sheetId: "sheet-2", range: range(0, 0, 2, 2)});
});

it("Create PivotTable from a blank cell: the source field starts empty, picks data elsewhere, and Create uses it", async () => {
  const session = await workbook();
  const blank = {activeCell: {row: 10, col: 8}, ranges: [range(10, 8, 10, 8)]};
  session.select("sheet-1", blank);
  const {view, onClose} = createPivot(session);
  const dialog = await view.findByRole("dialog", {name: "Create PivotTable"});
  const source = within(dialog).getByTestId("workbook-pivot-insert-source") as HTMLInputElement;
  expect(source.value).toBe("");
  expect(within(dialog).queryByRole("alert")).toBeNull();
  expect((within(dialog).getByRole("button", {name: "Create"}) as HTMLButtonElement).disabled).toBe(false);
  fireEvent.click(within(dialog).getByTestId("workbook-pivot-insert-source-pick"));
  select(session, "sheet-1", range(0, 0, 2, 1));
  key("Enter");
  expect(session.snapshot()).toMatchObject({selection: blank, referencePick: null});
  expect(source.value).toBe("A1:B3");
  await act(async () => {fireEvent.click(within(dialog).getByRole("button", {name: "Create"}));});
  await vi.waitFor(() => expect(onClose).toHaveBeenCalledTimes(1));
  const report = session.snapshot().workbook.pivotReports()[0]!;
  expect(session.snapshot().workbook.pivotEditor(report.id)!.source).toMatchObject({kind: "range", sheetId: "sheet-1", range: range(0, 0, 2, 1)});
});

it("Create table: a typed reference to another sheet is rejected at OK; the dialog and workbook stay as they were", async () => {
  const session = await workbook(), {view, grid, dispose} = workspace(session);
  try {
    const {dialog, input} = await openCreateTable(view, grid);
    const before = session.snapshot();
    fireEvent.change(input, {target: {value: "'Data 2'!A1:C3"}});
    await act(async () => {fireEvent.click(within(dialog).getByRole("button", {name: "OK"}));});
    await vi.waitFor(() => expect(within(dialog).getByRole("alert").textContent).toBe("Enter a range on this worksheet."));
    expect(view.getByRole("dialog", {name: "Create table"})).toBe(dialog);
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toEqual(before.history);
  } finally {dispose();}
});

it("Create PivotTable destination: picking on another sheet sets the worksheet and the cell; Escape cancels", async () => {
  const session = await workbook(), {view, onClose} = createPivot(session);
  const dialog = await view.findByRole("dialog", {name: "Create PivotTable"});
  fireEvent.change(within(dialog).getByRole("combobox", {name: "Destination"}), {target: {value: "existingSheet"}});
  const anchor = () => within(dialog).getByTestId("workbook-pivot-insert-anchor") as HTMLInputElement;
  const worksheet = () => within(dialog).getByRole("combobox", {name: "Worksheet"}) as HTMLSelectElement;
  expect([worksheet().value, anchor().value]).toEqual(["sheet-1", "A1"]);
  fireEvent.click(within(dialog).getByTestId("workbook-pivot-insert-anchor-pick"));
  select(session, "sheet-2", range(7, 5, 9, 6));
  expect(dialog.getAttribute("data-collapsed")).toBe("true");
  expect(within(dialog).queryByTestId("workbook-pivot-insert-source")).toBeNull();
  expect(anchor().value).toBe("'Data 2'!F8:G10");
  key("Escape");
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
  expect([worksheet().value, anchor().value]).toEqual(["sheet-1", "A1"]);
  fireEvent.click(within(dialog).getByTestId("workbook-pivot-insert-anchor-pick"));
  select(session, "sheet-2", range(7, 5, 9, 6));
  key("Enter");
  // A single-cell destination takes the top-left cell of a dragged range (Excel).
  expect([worksheet().value, anchor().value]).toEqual(["sheet-2", "F8"]);
  await act(async () => {fireEvent.click(within(dialog).getByRole("button", {name: "Create"}));});
  await vi.waitFor(() => expect(onClose).toHaveBeenCalledTimes(1));
  expect(session.snapshot().workbook.pivotReports().map(report => [report.sheetId, report.anchor])).toEqual([["sheet-2", {row: 7, col: 5}]]);
});

it("Text to columns destination: Escape cancels, Enter commits, a pick on another sheet is rejected, and the source stays put", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  sessions.push(session);
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Tea,12"}, {row: 1, col: 0, input: "Coffee,5"}]});
  await session.createSheet("Data 2");
  const source = {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 1, 0)]};
  session.select("sheet-1", source);
  const view = render(<WorkbookTextToColumnsDialog session={session} displayLanguage="en" onClose={() => {}} returnFocusToGrid={() => {}} />);
  const dialog = view.getByRole("dialog");
  const anchor = () => within(dialog).getByTestId("text-to-columns-destination-anchor") as HTMLInputElement;
  expect(anchor().value).toBe("A1");
  fireEvent.click(within(dialog).getByTestId("text-to-columns-destination-anchor-pick"));
  select(session, "sheet-1", range(4, 3, 4, 3));
  expect(dialog.getAttribute("data-collapsed")).toBe("true");
  expect(within(dialog).queryByTestId("text-to-columns-preview")).toBeNull();
  expect(within(dialog).queryByTestId("text-to-columns-apply")).toBeNull();
  expect(anchor().value).toBe("D5");
  key("Escape");
  expect(session.snapshot()).toMatchObject({selection: source, referencePick: null});
  expect(anchor().value).toBe("A1");
  fireEvent.click(within(dialog).getByTestId("text-to-columns-destination-anchor-pick"));
  select(session, "sheet-2", range(0, 0, 0, 0));
  expect(within(dialog).getByRole("alert").textContent).toBe("Select cells on this field’s own sheet.");
  key("Enter");
  expect(session.snapshot().referencePick).toMatchObject({targetId: "textToColumns:destination", sheetPolicy: "owner"});
  select(session, "sheet-1", range(4, 3, 6, 4));
  expect(anchor().value).toBe("D5:E7");
  key("Enter");
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: source, referencePick: null});
  expect(dialog.hasAttribute("data-collapsed")).toBe(false);
  // The starting cell is the top-left cell of the dragged range (Excel).
  expect(anchor().value).toBe("D5");
  expect(within(dialog).getByTestId("text-to-columns-output-range").textContent).toBe("Sheet1!D5:E6");
  expect(dialog.textContent).toContain("Split the text in A1:A2 into separate columns.");
});
