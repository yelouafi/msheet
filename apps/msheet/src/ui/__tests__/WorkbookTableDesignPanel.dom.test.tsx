// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {WorkbookTableDesignPanel} from "../WorkbookTableDesignPanel";
afterEach(cleanup);
type Session = ReturnType<typeof createWorkbookSession>;
const panel = (session: Session, tableId: string, handlers: {returnFocusToGrid?(): void; onTargetLost?(): void} = {}) =>
  <WorkbookTableDesignPanel session={session} tableId={tableId} displayLanguage="en" onClose={() => {}} onOutcome={() => {}} onError={() => {}}
    returnFocusToGrid={handlers.returnFocusToGrid ?? (() => {})} onTargetLost={handlers.onTargetLost} />;
async function setup(text = "Name\tAmount\nA\t2\nB\t3", range = "A1:B3") {
  const session = createWorkbookSession({}, () => {});
  await session.pasteText(text); await session.createTableFromReference(range, true);
  const tableId = Object.keys(session.snapshot().workbook.tables)[0];
  return {session, tableId, view: render(panel(session, tableId))};
}
const nameField = (view: ReturnType<typeof render>) => view.getByRole("textbox", {name: "Table name"}) as HTMLInputElement;
const control = (view: ReturnType<typeof render>, testId: string) => view.getByTestId(testId) as HTMLButtonElement;

it("renames on Enter, keeps a rejected name with its error, and shows the restored name after undo", async () => {
  const {session, view, tableId} = await setup();
  try {
    const before = session.snapshot().workbook.tables[tableId], depth = session.snapshot().history.undoDepth;
    fireEvent.change(nameField(view), {target: {value: "Sales"}});
    fireEvent.keyDown(nameField(view), {key: "Enter"});
    await waitFor(() => expect(session.snapshot().workbook.tables[tableId].name).toBe("Sales"));
    expect(session.snapshot().history.undoDepth).toBe(depth + 1);
    fireEvent.change(nameField(view), {target: {value: "A1"}});
    fireEvent.keyDown(nameField(view), {key: "Enter"});
    await waitFor(() => expect(view.getByRole("alert")).toBeTruthy());
    expect(nameField(view).value).toBe("A1");
    expect(session.snapshot().workbook.tables[tableId].name).toBe("Sales");
    fireEvent.keyDown(nameField(view), {key: "Escape"});
    expect(nameField(view).value).toBe("Sales");
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.tables[tableId]).toEqual(before);
    expect(nameField(view).value).toBe("Table1");
    expect(view.getByTestId("panel-target").textContent).toBe("Table1 · Sheet1 · A1:B3");
  } finally {view.unmount(); session.dispose();}
});

it("toggles style options live, then converts to a range: focus returns to the grid and the target is lost", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.pasteText("Name\tAmount\nA\t2\nB\t3"); await session.createTableFromReference("A1:B3", true);
  const tableId = Object.keys(session.snapshot().workbook.tables)[0], returnFocusToGrid = vi.fn(), onTargetLost = vi.fn();
  const view = render(panel(session, tableId, {returnFocusToGrid, onTargetLost}));
  try {
    const options = view.getAllByRole("checkbox") as HTMLInputElement[];
    expect(options.map(option => option.checked)).toEqual([true, false, true, false, false, false, true]);
    fireEvent.click(view.getByRole("checkbox", {name: "Total row"}));
    await waitFor(() => expect(session.snapshot().workbook.tables[tableId].showTotals).toBe(true));
    await waitFor(() => expect((view.getByRole("checkbox", {name: "Banded rows"}) as HTMLInputElement).disabled).toBe(false));
    fireEvent.click(view.getByRole("checkbox", {name: "Banded rows"}));
    await waitFor(() => expect(session.snapshot().workbook.tables[tableId].style?.bandedRows).toBe(false));
    expect((view.getByRole("checkbox", {name: "Banded rows"}) as HTMLInputElement).checked).toBe(false);
    await waitFor(() => expect(view.getByRole("button", {name: "Convert to range"}).hasAttribute("disabled")).toBe(false));
    const before = session.snapshot().workbook.document();
    fireEvent.click(view.getByRole("button", {name: "Convert to range"}));
    await waitFor(() => expect(onTargetLost).toHaveBeenCalledTimes(1));
    expect(view.queryByTestId("workbook-table-design-panel")).toBeNull();
    expect(returnFocusToGrid).toHaveBeenCalledTimes(1);
    expect(Object.keys(session.snapshot().workbook.tables)).toHaveLength(0);
    expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 1})?.input).toBe("2");
    await act(async () => {await session.undo();}); expect(session.snapshot().workbook.document()).toEqual(before);
  } finally {view.unmount(); session.dispose();}
});

it("stays on its table wherever the selection goes, and enables row and column edits only inside it", async () => {
  const {session, view} = await setup();
  try {
    act(() => session.goTo("D5"));
    expect(view.getByTestId("panel-target").textContent).toBe("Table1 · Sheet1 · A1:B3");
    expect(nameField(view).value).toBe("Table1");
    expect(view.queryByTestId("workbook-table-row-insertAfter")).toBeNull();
    expect(view.getByText("Select cells in this table to insert or delete its rows and columns.")).toBeTruthy();
    act(() => session.goTo("A2"));
    expect(control(view, "workbook-table-row-insertAfter").disabled).toBe(false);
    expect(view.queryByText("Select cells in this table to insert or delete its rows and columns.")).toBeNull();
    // Inside another table, the row and column edits (which would edit that table) are not offered.
    await act(async () => {
      await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 4, input: "Item"}, {row: 1, col: 4, input: "X"}]});
      await session.createTableFromReference("E1:E2", true);
      session.goTo("E2");
    });
    expect(Object.keys(session.snapshot().workbook.tables)).toHaveLength(2);
    expect(view.getByTestId("panel-target").textContent).toBe("Table1 · Sheet1 · A1:B3");
    expect(view.queryByTestId("workbook-table-row-insertAfter")).toBeNull();
  } finally {view.unmount(); session.dispose();}
});

it("disables every control on a protected sheet", async () => {
  const {session, view, tableId} = await setup();
  try {
    act(() => session.goTo("A2"));
    await act(async () => {await session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});});
    const before = session.snapshot();
    const checkboxes = view.getAllByRole("checkbox") as HTMLInputElement[];
    expect(checkboxes).toHaveLength(7);
    expect(checkboxes.every(box => box.disabled)).toBe(true);
    expect(nameField(view).closest("fieldset")?.disabled).toBe(true);
    expect((view.getByRole("button", {name: "Convert to range"}) as HTMLButtonElement).disabled).toBe(true);
    expect(control(view, "workbook-table-row-insertAfter").disabled).toBe(true);
    fireEvent.click(view.getByRole("checkbox", {name: "Total row"}));
    expect(session.snapshot()).toBe(before);
    expect(session.snapshot().workbook.tables[tableId].showTotals).toBeFalsy();
  } finally {view.unmount(); session.dispose();}
});

it("sorts by multiple chosen columns with Apply and restores the original rows through undo", async () => {
  const {session, view} = await setup("Name\tAmount\nB\t2\nA\t1\nA\t3", "A1:B4");
  try {
    fireEvent.click(view.getByRole("button", {name: "Add level"}));
    fireEvent.change(view.getByRole("combobox", {name: "Order 2"}), {target: {value: "desc"}});
    act(() => {session.copySelection();});
    const copied = session.snapshot().clipboard, before = session.snapshot().workbook.document();
    fireEvent.click(view.getByRole("button", {name: "Apply"}));
    await waitFor(() => expect([1, 2, 3].map(row => session.snapshot().workbook.cell("sheet-1", {row, col: 1})?.input)).toEqual(["3", "1", "2"]));
    expect(session.snapshot().clipboardOverlayVisible).toBe(false);
    expect(session.snapshot().clipboard).toBe(copied);
    await act(async () => {await session.undo();}); expect(session.snapshot().workbook.document()).toEqual(before);
    // The draft stays for another Apply.
    expect((view.getByRole("combobox", {name: "Order 2"}) as HTMLSelectElement).value).toBe("desc");
    fireEvent.click(view.getByRole("button", {name: "Delete level 2"})); expect(view.queryByRole("combobox", {name: "Order 2"})).toBeNull();
  } finally {view.unmount(); session.dispose();}
});

it("keeps the sort draft and shows the failure when execution fails", async () => {
  const {session, view, tableId} = await setup(), before = session.snapshot();
  const rejected = {...session, execute: vi.fn(session.execute).mockRejectedValueOnce(Error("Sort failed"))};
  view.rerender(panel(rejected, tableId));
  try {
    fireEvent.change(view.getByRole("combobox", {name: "Order 1"}), {target: {value: "desc"}});
    fireEvent.click(view.getByRole("button", {name: "Apply"}));
    expect(await view.findByRole("alert")).toHaveProperty("textContent", "Sort failed");
    expect((view.getByRole("combobox", {name: "Order 1"}) as HTMLSelectElement).value).toBe("desc");
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  } finally {view.unmount(); session.dispose();}
});

it("inserts and deletes table columns through captured session descriptors and restores them through undo", async () => {
  const {session, view, tableId} = await setup();
  try {
    const user = userEvent.setup();
    act(() => {session.goTo("A1");});
    await user.click(control(view, "workbook-table-column-insertBefore"));
    await waitFor(() => expect(session.snapshot().workbook.tables[tableId].columns.map(column => column.name)).toEqual(["Column1", "Name", "Amount"]));
    act(() => {session.goTo("A1");});
    await waitFor(() => expect(control(view, "workbook-table-column-delete").disabled).toBe(false));
    await user.click(control(view, "workbook-table-column-delete"));
    await waitFor(() => expect(session.snapshot().workbook.tables[tableId].columns.map(column => column.name)).toEqual(["Name", "Amount"]));
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.tables[tableId].columns.map(column => column.name)).toEqual(["Column1", "Name", "Amount"]);
  } finally {view.unmount(); session.dispose();}
});

it("appends and deletes body rows while keeping headers and undo", async () => {
  const {session, view, tableId} = await setup();
  try {
    const user = userEvent.setup();
    act(() => {session.goTo("A1");});
    expect(control(view, "workbook-table-row-delete").disabled).toBe(true);
    act(() => {session.goTo("A3");});
    await user.click(control(view, "workbook-table-row-insertAfter"));
    await waitFor(() => expect(session.snapshot().workbook.tables[tableId].range.end.row).toBe(3));
    act(() => {session.goTo("A4");});
    await waitFor(() => expect(control(view, "workbook-table-row-delete").disabled).toBe(false));
    await user.click(control(view, "workbook-table-row-delete"));
    await waitFor(() => expect(session.snapshot().workbook.tables[tableId].range.end.row).toBe(2));
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.tables[tableId].range.end.row).toBe(3);
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("Name");
  } finally {view.unmount(); session.dispose();}
});

it.each(["row", "column"] as const)("edits every selected table %s", async axis => {
  const {session, view, tableId} = await setup();
  try {
    const user = userEvent.setup();
    act(() => {session.goTo(axis === "row" ? "A2:B3" : "A1:B3");});
    const before = session.snapshot();
    if (axis === "column") expect(control(view, "workbook-table-column-delete").disabled).toBe(true);
    await user.click(control(view, `workbook-table-${axis}-insertAfter`));
    await waitFor(() => expect(axis === "row" ? session.snapshot().workbook.tables[tableId].range.end.row : session.snapshot().workbook.tables[tableId].columns.length).toBe(4));
    expect(session.snapshot().selection.ranges).toEqual([axis === "row"
      ? {start: {row: 3, col: 0}, end: {row: 4, col: 1}}
      : {start: {row: 0, col: 2}, end: {row: 2, col: 3}}]);
    const inserted = session.snapshot();
    await waitFor(() => expect(control(view, `workbook-table-${axis}-delete`).disabled).toBe(false));
    await user.click(control(view, `workbook-table-${axis}-delete`));
    await waitFor(() => expect(axis === "row" ? session.snapshot().workbook.tables[tableId].range.end.row : session.snapshot().workbook.tables[tableId].columns.length).toBe(2));
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(inserted.workbook.document());
    expect(session.snapshot().selection).toEqual(inserted.selection);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().selection).toEqual(before.selection);
  } finally {view.unmount(); session.dispose();}
});

it("returns focus to the grid after a row edit and stays open", async () => {
  const session = createWorkbookSession({}, () => {}), returnFocusToGrid = vi.fn();
  await session.pasteText("Name\tAmount\nA\t2\nB\t3"); await session.createTableFromReference("A1:B3", true); session.goTo("A2");
  const view = render(panel(session, Object.keys(session.snapshot().workbook.tables)[0], {returnFocusToGrid}));
  try {
    fireEvent.click(view.getByTestId("workbook-table-row-insertAfter"));
    expect(returnFocusToGrid).toHaveBeenCalledTimes(1);
    await waitFor(() => expect(Object.values(session.snapshot().workbook.tables)[0]!.range.end.row).toBe(3));
    expect(view.getByTestId("workbook-table-design-panel")).toBeTruthy();
  } finally {view.unmount(); session.dispose();}
});

it("edits only its own table while another sheet, holding another table, is active", async () => {
  const {session, view, tableId} = await setup("Name\tAmount\nB\t2\nA\t1", "A1:B3");
  try {
    await act(async () => {
      await session.createSheet("Other");
      await session.pasteText("Item\tQty\nZ\t9\nY\t8");
      await session.createTableFromReference("A1:B3", true);
      session.goTo("A2");
    });
    const other = Object.keys(session.snapshot().workbook.tables).find(id => id !== tableId)!;
    const original = session.snapshot(), depth = original.history.undoDepth;
    expect(original.activeSheetId).toBe("sheet-2");
    expect(view.getByTestId("panel-target").textContent).toBe("Table1 · Sheet1 · A1:B3");
    fireEvent.click(view.getByRole("checkbox", {name: "Banded columns"}));
    await waitFor(() => expect(session.snapshot().workbook.tables[tableId].style?.bandedColumns).toBe(true));
    expect(session.snapshot().workbook.tables[other]).toEqual(original.workbook.tables[other]);
    expect(session.snapshot().history.undoDepth).toBe(depth + 1);
    await waitFor(() => expect((view.getByRole("button", {name: "Apply"}) as HTMLButtonElement).disabled).toBe(false));
    fireEvent.click(view.getByRole("button", {name: "Apply"}));
    await waitFor(() => expect([1, 2].map(row => session.snapshot().workbook.cell("sheet-1", {row, col: 0})?.input)).toEqual(["A", "B"]));
    expect([1, 2].map(row => session.snapshot().workbook.cell("sheet-2", {row, col: 0})?.input)).toEqual(["Z", "Y"]);
    expect(session.snapshot().history.undoDepth).toBe(depth + 2);
    await act(async () => {await session.undo(); await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(original.workbook.document());
  } finally {view.unmount(); session.dispose();}
});

it("retains a rejected whole table resize draft with the localized reason", async () => {
  const {session, view} = await setup();
  try {
    const before = session.snapshot().workbook.document();
    const input = view.getByTestId("workbook-table-resize-range") as HTMLInputElement;
    fireEvent.change(input, {target: {value: "C:C"}});
    fireEvent.click(view.getByRole("button", {name: "Resize"}));
    await waitFor(() => expect(view.getByRole("alert").textContent).toBe("Entire rows or columns are not supported here yet."));
    expect(input.value).toBe("C:C");
    expect(Object.keys(session.snapshot().workbook.tables)).toHaveLength(1);
    expect(session.snapshot().workbook.document()).toEqual(before);
  } finally {view.unmount(); session.dispose();}
});
