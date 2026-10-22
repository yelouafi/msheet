// @vitest-environment jsdom
// Range inputs in inspector panels are ReferenceFields on the session's pick API (docs/ui-shell.md, "ReferenceField"):
// PivotTable source, move and duplicate locations (any sheet) and the table design panel's resize (owner sheet). They
// stay one-shot sections with their own button; their fields pick: Escape cancels and restores the selection, Enter
// commits into the draft, and the panel stays open.
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/session", () => {throw new Error("Panel reference fields must use the current session entry point.");});
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookPivotTablePanel} from "../WorkbookPivotTablePanel";
import {WorkbookTableDesignPanel} from "../WorkbookTableDesignPanel";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {WorkbookInteractionController} from "@msheet/interaction";

const sessions: WorkbookSession[] = [];
afterEach(() => {cleanup(); for (const session of sessions.splice(0)) session.dispose();});
const range = (top: number, left: number, bottom: number, right: number) => ({start: {row: top, col: left}, end: {row: bottom, col: right}});
const select = (session: WorkbookSession, sheetId: string, cells: ReturnType<typeof range>) =>
  act(() => session.select(sheetId, {activeCell: cells.start, ranges: [cells]}));
const key = (name: string) => fireEvent.keyDown(document.body, {key: name});

/** A report at F6 on Sheet1 over A1:B3, and Month/Sales rows in A1:B4 of "Data 2". F6 is selected. */
async function pivotFixture() {
  const session = createWorkbookSession({rows: 30, cols: 18}, () => {}), sheetId = "sheet-1";
  sessions.push(session);
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 5, col: 5},
    source: {kind: "range", sheetId, range: range(0, 0, 2, 1), fieldIds: ["month", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  await session.createSheet("Data 2");
  session.select("sheet-2", {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 0, 0)]});
  await session.pasteText("Month\tSales\nJan\t1\nFeb\t2\nMar\t3");
  const prior = {activeCell: {row: 5, col: 5}, ranges: [range(5, 5, 5, 5)]};
  session.select(sheetId, prior);
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  return {session, view, prior};
}
function openSection(root: HTMLElement) {
  const toggle = root.querySelector<HTMLElement>(":scope > [data-panel-section-toggle]")!;
  if (toggle.getAttribute("aria-expanded") !== "true") fireEvent.click(toggle);
  return within(root);
}

it("PivotTable source: Escape cancels and restores, Enter commits a range on another sheet with its sheet, Apply changes the source", async () => {
  const {session, view, prior} = await pivotFixture();
  const section = openSection(view.getByTestId("workbook-pivot-source"));
  const field = () => section.getByTestId("workbook-pivot-source-range") as HTMLInputElement;
  const sheet = () => section.getByRole("combobox", {name: "Source worksheet"}) as HTMLSelectElement;
  expect([sheet().value, field().value]).toEqual(["sheet-1", "A1:B3"]);
  fireEvent.click(section.getByTestId("workbook-pivot-source-range-pick"));
  select(session, "sheet-2", range(0, 0, 3, 1));
  expect(field().value).toBe("'Data 2'!A1:B4");
  key("Escape");
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
  expect([sheet().value, field().value]).toEqual(["sheet-1", "A1:B3"]);
  fireEvent.click(section.getByTestId("workbook-pivot-source-range-pick"));
  select(session, "sheet-2", range(0, 0, 3, 1));
  key("Enter");
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
  expect([sheet().value, field().value]).toEqual(["sheet-2", "A1:B4"]);
  expect(view.getByTestId("workbook-pivot-panel")).toBeTruthy();
  const depth = session.snapshot().history.undoDepth;
  fireEvent.submit(section.getByRole("button", {name: "Apply"}).closest("form")!);
  await waitFor(() => expect(session.snapshot().workbook.pivotEditor("pivot-1")!.source).toMatchObject({kind: "range", sheetId: "sheet-2", range: range(0, 0, 3, 1)}));
  expect(session.snapshot().history.undoDepth).toBe(depth + 1);
});

it.each([
  {section: "workbook-pivot-placement", field: "workbook-pivot-move-anchor", button: "Move"},
  {section: "workbook-pivot-duplicate", field: "workbook-pivot-duplicate-anchor", button: "Duplicate"},
])("PivotTable $button location: Escape cancels, Enter commits a cell on another sheet and selects that sheet", async ({section: sectionId, field: fieldId, button}) => {
  const {session, view, prior} = await pivotFixture();
  const section = openSection(view.getByTestId(sectionId));
  const field = () => section.getByTestId(fieldId) as HTMLInputElement;
  const sheet = () => section.getByRole("combobox", {name: "Worksheet"}) as HTMLSelectElement;
  const before = field().value;
  fireEvent.click(section.getByTestId(`${fieldId}-pick`));
  select(session, "sheet-2", range(7, 10, 9, 11));
  expect(field().value).toBe("'Data 2'!K8:L10");
  key("Escape");
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
  expect([sheet().value, field().value]).toEqual(["sheet-1", before]);
  fireEvent.click(section.getByTestId(`${fieldId}-pick`));
  select(session, "sheet-2", range(7, 10, 9, 11));
  key("Enter");
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
  // A single-cell location takes the top-left cell of a dragged range (Excel).
  expect([sheet().value, field().value]).toEqual(["sheet-2", "K8"]);
  fireEvent.submit(section.getByRole("button", {name: button}).closest("form")!);
  await waitFor(() => expect(session.snapshot().workbook.pivotReports().some(report => report.sheetId === "sheet-2")).toBe(true));
  expect(session.snapshot().workbook.pivotReports().map(report => [report.sheetId, report.anchor]))
    .toEqual(button === "Move" ? [["sheet-2", {row: 7, col: 10}]] : [["sheet-1", {row: 5, col: 5}], ["sheet-2", {row: 7, col: 10}]]);
});

it("PivotTable source: picking another report's cells keeps this report's panel and its pick (no inspector switch)", async () => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, name) {return Reflect.get(target, name) ?? (() => {});}});
  const spy = vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 30, cols: 18}, () => {}), sheetId = "sheet-1";
  sessions.push(session);
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  for (const [name, col] of [["First", 5], ["Second", 11]] as const)
    expect((await session.execute({kind: "pivot.create", name, sheetId, anchor: {row: 5, col},
      source: {kind: "range", sheetId, range: range(0, 0, 2, 1), fieldIds: ["month", "sales"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const prior = {activeCell: {row: 5, col: 5}, ranges: [range(5, 5, 5, 5)]};
  session.select(sheetId, prior);
  const controller = new WorkbookInteractionController(session, () => {});
  const view = render(<WorkbookWorkspace session={session} controller={controller} onError={() => {}} viewport={{width: 800, height: 500, scrollLeft: 0, scrollTop: 0}} />);
  try {
    const name = () => (view.getByTestId("workbook-pivot-name") as HTMLInputElement).value;
    await waitFor(() => expect(name()).toBe("First"));
    const section = openSection(view.getByTestId("workbook-pivot-source"));
    fireEvent.click(section.getByTestId("workbook-pivot-source-range-pick"));
    select(session, sheetId, range(5, 11, 7, 12));
    expect(name()).toBe("First");
    expect(session.snapshot().referencePick).toMatchObject({targetId: "pivotSource:pivot-1"});
    key("Enter");
    expect(session.snapshot()).toMatchObject({selection: prior, referencePick: null});
    expect(name()).toBe("First");
    expect((view.getByTestId("workbook-pivot-source-range") as HTMLInputElement).value).toBe("L6:M8");
    // Outside a pick, selecting the other report switches the inspector as before.
    select(session, sheetId, range(5, 11, 5, 11));
    await waitFor(() => expect(name()).toBe("Second"));
  } finally {view.unmount(); controller.dispose(); spy.mockRestore();}
});

async function tableFixture() {
  const session = createWorkbookSession({}, () => {});
  sessions.push(session);
  await session.pasteText("Name\tAmount\nA\t2\nB\t3");
  await session.createTableFromReference("A1:B3", true);
  await session.createSheet("Data 2");
  const prior = {activeCell: {row: 6, col: 6}, ranges: [range(6, 6, 6, 6)]};
  session.select("sheet-1", prior);
  const tableId = Object.keys(session.snapshot().workbook.tables)[0]!;
  const view = render(<WorkbookTableDesignPanel session={session} tableId={tableId} displayLanguage="en" onClose={() => {}}
    onOutcome={() => {}} onError={() => {}} returnFocusToGrid={() => {}} />);
  return {session, view, tableId, prior, field: () => view.getByTestId("workbook-table-resize-range") as HTMLInputElement};
}

it("table resize: Escape cancels and restores, Enter commits, Resize applies one undoable step", async () => {
  const {session, view, tableId, prior, field} = await tableFixture();
  expect(field().value).toBe("A1:B3");
  fireEvent.click(view.getByTestId("workbook-table-resize-range-pick"));
  select(session, "sheet-1", range(0, 0, 4, 2));
  expect(field().value).toBe("A1:C5");
  key("Escape");
  expect(session.snapshot()).toMatchObject({selection: prior, referencePick: null});
  expect(field().value).toBe("A1:B3");
  fireEvent.click(view.getByTestId("workbook-table-resize-range-pick"));
  select(session, "sheet-1", range(0, 0, 4, 2));
  key("Enter");
  expect(session.snapshot()).toMatchObject({selection: prior, referencePick: null});
  expect(field().value).toBe("A1:C5");
  const depth = session.snapshot().history.undoDepth;
  fireEvent.click(view.getByRole("button", {name: "Resize"}));
  await waitFor(() => expect(session.snapshot().workbook.tables[tableId]!.range).toEqual(range(0, 0, 4, 2)));
  expect(session.snapshot().history.undoDepth).toBe(depth + 1);
  expect(field().value).toBe("A1:C5");
  await act(async () => {await session.undo();});
  expect(session.snapshot().workbook.tables[tableId]!.range).toEqual(range(0, 0, 2, 1));
  expect(field().value).toBe("A1:B3");
});

it("table resize: rejects a pick on another sheet and a range that moves the table's top-left cell, dispatching nothing", async () => {
  const {session, view, tableId, field} = await tableFixture();
  const before = session.snapshot();
  fireEvent.click(view.getByTestId("workbook-table-resize-range-pick"));
  select(session, "sheet-2", range(0, 0, 4, 2));
  expect(view.getByRole("alert").textContent).toBe("Select cells on this field’s own sheet.");
  key("Enter");
  expect(session.snapshot().referencePick).toMatchObject({targetId: `tableResize:${tableId}`, sheetPolicy: "owner"});
  key("Escape");
  fireEvent.change(field(), {target: {value: "B1:C5"}});
  fireEvent.click(view.getByRole("button", {name: "Resize"}));
  expect(view.getByRole("alert").textContent).toBe("The table must keep its top-left cell, A1.");
  fireEvent.change(field(), {target: {value: "'Data 2'!A1:C5"}});
  fireEvent.click(view.getByRole("button", {name: "Resize"}));
  expect(view.getByRole("alert").textContent).toBe("Enter a range on the table’s sheet, like A1:D20.");
  await act(async () => {await Promise.resolve();});
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toEqual(before.history);
});
