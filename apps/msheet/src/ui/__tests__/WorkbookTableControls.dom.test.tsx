// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {WorkbookTableControls} from "../WorkbookTableControls";
afterEach(cleanup);
async function setup() {
  const session = createWorkbookSession({}, () => {});
  await session.pasteText("Name\tAmount\nA\t2\nB\t3"); await session.createTableFromReference("A1:B3", true);
  const view = render(<WorkbookTableControls session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} returnFocusToGrid={() => {}} />);
  fireEvent.click(view.getByText("Table1"));
  return {session, view, tableId: Object.keys(session.snapshot().workbook.tables)[0]};
}
it("renames tables, retains rejected drafts, and restores names through undo", async () => {
  const {session, view, tableId} = await setup();
  fireEvent.change(view.getByRole("textbox", {name: "Table name"}), {target: {value: "Sales"}});
  fireEvent.click(view.getByRole("button", {name: "Apply"}));
  await waitFor(() => expect(session.snapshot().workbook.tables[tableId].name).toBe("Sales"));
  await waitFor(() => expect((view.getByRole("button", {name: "Apply"}) as HTMLButtonElement).disabled).toBe(false));
  fireEvent.change(view.getByRole("textbox", {name: "Table name"}), {target: {value: "A1"}});
  fireEvent.click(view.getByRole("button", {name: "Apply"}));
  await waitFor(() => expect(view.getByRole("alert")).toBeTruthy());
  expect((view.getByRole("textbox") as HTMLInputElement).value).toBe("A1");
  expect(session.snapshot().workbook.tables[tableId].name).toBe("Sales");
  await act(async () => {await session.undo();}); expect(session.snapshot().workbook.tables[tableId].name).toBe("Table1");
  view.unmount(); session.dispose();
});
it("toggles table options then converts to a range with exact undo", async () => {
  const {session, view, tableId} = await setup();
  const options = view.getAllByRole("checkbox");
  fireEvent.click(options[1]);
  await waitFor(() => expect(session.snapshot().workbook.tables[tableId].showTotals).toBe(true));
  await waitFor(() => expect((options[2] as HTMLInputElement).disabled).toBe(false));
  fireEvent.click(options[2]);
  await waitFor(() => expect(session.snapshot().workbook.tables[tableId].style?.bandedRows).toBe(false));
  await waitFor(() => expect((view.getByRole("button", {name: "Convert to range"}) as HTMLButtonElement).disabled).toBe(false));
  const before = session.snapshot().workbook.document();
  fireEvent.click(view.getByRole("button", {name: "Convert to range"}));
  await waitFor(() => expect(view.queryByTestId("workbook-table-controls")).toBeNull());
  expect(Object.keys(session.snapshot().workbook.tables)).toHaveLength(0);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 1})?.input).toBe("2");
  await act(async () => {await session.undo();}); expect(session.snapshot().workbook.document()).toEqual(before);
  view.unmount(); session.dispose();
});
it("follows the active table and hides controls outside it or while editing", async () => {
  const {session, view} = await setup();
  act(() => session.goTo("D5")); expect(view.queryByTestId("workbook-table-controls")).toBeNull();
  act(() => session.goTo("A2")); expect(view.getByTestId("workbook-table-controls")).toBeTruthy();
  act(() => session.beginEdit()); expect(view.queryByTestId("workbook-table-controls")).toBeNull();
  view.unmount(); session.dispose();
});

it("sorts by multiple chosen columns and restores the original rows through undo", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.pasteText("Name\tAmount\nB\t2\nA\t1\nA\t3"); await session.createTableFromReference("A1:B4", true);
  const view = render(<WorkbookTableControls session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} returnFocusToGrid={() => {}} />);
  fireEvent.click(view.getByText("Table1"));
  fireEvent.click(view.getByRole("button", {name: "Add Level"}));
  fireEvent.change(view.getByRole("combobox", {name: "Order 2"}), {target: {value: "desc"}});
  act(() => {session.copySelection();});
  const copied = session.snapshot().clipboard;
  const before = session.snapshot().workbook.document();
  fireEvent.click(view.getByRole("button", {name: "Sort"}));
  await waitFor(() => expect([1, 2, 3].map(row => session.snapshot().workbook.cell("sheet-1", {row, col: 1})?.input)).toEqual(["3", "1", "2"]));
  expect(session.snapshot().clipboardOverlayVisible).toBe(false);
  expect(session.snapshot().clipboard).toBe(copied);
  await act(async () => {await session.undo();}); expect(session.snapshot().workbook.document()).toEqual(before);
  fireEvent.click(view.getByText("Table1"));
  fireEvent.click(view.getByRole("button", {name: "Delete Level 2"})); expect(view.queryByRole("combobox", {name: "Order 2"})).toBeNull();
  view.unmount(); session.dispose();
});
it("inserts and deletes table columns through captured session descriptors and restores them through undo", async () => {
  const {session, view, tableId} = await setup();
  try {
    act(() => {session.goTo("A1");});
    fireEvent.click(view.getByTestId("workbook-table-column-insertBefore"));
    await waitFor(() => expect(session.snapshot().workbook.tables[tableId].columns.map(column => column.name)).toEqual(["Column1", "Name", "Amount"]));
    await waitFor(() => expect((view.getByTestId("workbook-table-column-delete") as HTMLButtonElement).disabled).toBe(false));
    act(() => {session.goTo("A1");});
    fireEvent.click(view.getByTestId("workbook-table-column-delete"));
    await waitFor(() => expect(session.snapshot().workbook.tables[tableId].columns.map(column => column.name)).toEqual(["Name", "Amount"]));
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.tables[tableId].columns.map(column => column.name)).toEqual(["Column1", "Name", "Amount"]);
  } finally {view.unmount(); session.dispose();}
});

it("appends and deletes body rows through table controls while keeping headers and undo", async () => {
  const {session, view, tableId} = await setup();
  try {
    act(() => {session.goTo("A1");});
    expect((view.getByTestId("workbook-table-row-delete") as HTMLButtonElement).disabled).toBe(true);
    act(() => {session.goTo("A3");});
    fireEvent.click(view.getByTestId("workbook-table-row-insertAfter"));
    await waitFor(() => expect(session.snapshot().workbook.tables[tableId].range.end.row).toBe(3));
    await waitFor(() => expect((view.getByTestId("workbook-table-row-delete") as HTMLButtonElement).disabled).toBe(false));
    act(() => {session.goTo("A4");});
    fireEvent.click(view.getByTestId("workbook-table-row-delete"));
    await waitFor(() => expect(session.snapshot().workbook.tables[tableId].range.end.row).toBe(2));
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.tables[tableId].range.end.row).toBe(3);
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("Name");
  } finally {view.unmount(); session.dispose();}
});

it("keeps sort controls and the draft visible when execution fails", async () => {
  const {session, view} = await setup(), before = session.snapshot();
  const rejected = {...session, execute: vi.fn(session.execute).mockRejectedValueOnce(Error("Sort failed"))};
  view.rerender(<WorkbookTableControls session={rejected} displayLanguage="en" onOutcome={() => {}} onError={() => {}} returnFocusToGrid={() => {}} />);
  try {
    fireEvent.click(view.getByRole("button", {name: "Sort"}));
    expect(await view.findByRole("alert")).toHaveProperty("textContent", "Error: Sort failed");
    expect((view.getByTestId("workbook-table-controls") as HTMLDetailsElement).open).toBe(true);
    expect(view.getByRole("combobox", {name: "Sort by 1"})).toBeTruthy();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  } finally {view.unmount(); session.dispose();}
});

it.each(["row", "column"] as const)("edits every selected table %s through the controls", async axis => {
  const {session, view, tableId} = await setup();
  try {
    act(() => {session.goTo(axis === "row" ? "A2:B3" : "A1:B3");});
    const before = session.snapshot();
    if (axis === "column") expect((view.getByTestId("workbook-table-column-delete") as HTMLButtonElement).disabled).toBe(true);
    fireEvent.click(view.getByTestId(`workbook-table-${axis}-insertAfter`));
    await waitFor(() => expect(axis === "row" ? session.snapshot().workbook.tables[tableId].range.end.row : session.snapshot().workbook.tables[tableId].columns.length).toBe(4));
    expect(session.snapshot().selection.ranges).toEqual([axis === "row"
      ? {start: {row: 3, col: 0}, end: {row: 4, col: 1}}
      : {start: {row: 0, col: 2}, end: {row: 2, col: 3}}]);
    await waitFor(() => expect((view.getByTestId(`workbook-table-${axis}-delete`) as HTMLButtonElement).disabled).toBe(false));
    const inserted = session.snapshot();
    fireEvent.click(view.getByTestId(`workbook-table-${axis}-delete`));
    await waitFor(() => expect(axis === "row" ? session.snapshot().workbook.tables[tableId].range.end.row : session.snapshot().workbook.tables[tableId].columns.length).toBe(2));
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(inserted.workbook.document());
    expect(session.snapshot().selection).toEqual(inserted.selection);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().selection).toEqual(before.selection);
  } finally {view.unmount(); session.dispose();}
});
