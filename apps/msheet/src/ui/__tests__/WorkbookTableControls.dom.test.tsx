// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {WorkbookTablePopover} from "../WorkbookTableControls";
import {TriggeredPopover} from "./popover-test-host";
afterEach(cleanup);
/** The table popover behind a "Table1" trigger, as the workspace opens it from Data > Table > Table options. */
const tablePopover = (session: ReturnType<typeof createWorkbookSession>, returnFocusToGrid = () => {}) =>
  <TriggeredPopover testId="workbook-table-controls" label="Table1">{props =>
    <WorkbookTablePopover session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} returnFocusToGrid={returnFocusToGrid} {...props} />}</TriggeredPopover>;
async function setup() {
  const session = createWorkbookSession({}, () => {});
  await session.pasteText("Name\tAmount\nA\t2\nB\t3"); await session.createTableFromReference("A1:B3", true);
  const view = render(tablePopover(session));
  fireEvent.click(view.getByTestId("workbook-table-controls-trigger"));
  return {session, view, tableId: Object.keys(session.snapshot().workbook.tables)[0]};
}
/** A visible table control: reopens the table popover through its trigger (a successful edit closes it). */
async function tableControl(view: ReturnType<typeof render>, user: ReturnType<typeof userEvent.setup>, testId: string) {
  const trigger = view.getByTestId("workbook-table-controls-trigger");
  if (trigger.getAttribute("aria-expanded") !== "true") await user.click(trigger);
  const control = view.getByTestId(testId) as HTMLButtonElement;
  expect(control.closest("[hidden]")).toBeNull();
  return control;
}
const closed = (view: ReturnType<typeof render>) => waitFor(() => expect(view.getByTestId("workbook-table-controls-trigger").getAttribute("aria-expanded")).toBe("false"));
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
  const before = session.snapshot().workbook.document(), returnFocusToGrid = vi.fn();
  view.rerender(tablePopover(session, returnFocusToGrid));
  expect(view.getByRole("dialog", {name: "Table1"})).toBeTruthy();
  fireEvent.click(view.getByRole("button", {name: "Convert to range"}));
  // The table is gone, so is its options dialog; focus went back to the grid and no popover scope is left to take Escape.
  await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
  expect(view.queryByTestId("workbook-table-controls-panel")).toBeNull();
  expect(returnFocusToGrid).toHaveBeenCalledTimes(1);
  expect(fireEvent.keyDown(document.body, {key: "Escape"})).toBe(true);
  expect(Object.keys(session.snapshot().workbook.tables)).toHaveLength(0);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 1})?.input).toBe("2");
  await act(async () => {await session.undo();}); expect(session.snapshot().workbook.document()).toEqual(before);
  view.unmount(); session.dispose();
});
it("follows the active table and hides controls outside it or while editing", async () => {
  const {session, view} = await setup();
  act(() => session.goTo("D5")); expect(view.queryByTestId("workbook-table-controls-panel")).toBeNull();
  act(() => session.goTo("A2")); expect(view.getByTestId("workbook-table-controls-panel")).toBeTruthy();
  act(() => session.beginEdit()); expect(view.queryByTestId("workbook-table-controls-panel")).toBeNull();
  view.unmount(); session.dispose();
});

it("sorts by multiple chosen columns and restores the original rows through undo", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.pasteText("Name\tAmount\nB\t2\nA\t1\nA\t3"); await session.createTableFromReference("A1:B4", true);
  const view = render(tablePopover(session));
  fireEvent.click(view.getByTestId("workbook-table-controls-trigger"));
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
  fireEvent.click(view.getByTestId("workbook-table-controls-trigger"));
  fireEvent.click(view.getByRole("button", {name: "Delete Level 2"})); expect(view.queryByRole("combobox", {name: "Order 2"})).toBeNull();
  view.unmount(); session.dispose();
});
it("inserts and deletes table columns through captured session descriptors and restores them through undo", async () => {
  const {session, view, tableId} = await setup();
  try {
    const user = userEvent.setup();
    act(() => {session.goTo("A1");});
    await user.click(await tableControl(view, user, "workbook-table-column-insertBefore"));
    await waitFor(() => expect(session.snapshot().workbook.tables[tableId].columns.map(column => column.name)).toEqual(["Column1", "Name", "Amount"]));
    await closed(view);
    act(() => {session.goTo("A1");});
    const remove = await tableControl(view, user, "workbook-table-column-delete");
    expect(remove.disabled).toBe(false);
    await user.click(remove);
    await waitFor(() => expect(session.snapshot().workbook.tables[tableId].columns.map(column => column.name)).toEqual(["Name", "Amount"]));
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.tables[tableId].columns.map(column => column.name)).toEqual(["Column1", "Name", "Amount"]);
  } finally {view.unmount(); session.dispose();}
});

it("appends and deletes body rows through table controls while keeping headers and undo", async () => {
  const {session, view, tableId} = await setup();
  try {
    const user = userEvent.setup();
    act(() => {session.goTo("A1");});
    expect((await tableControl(view, user, "workbook-table-row-delete")).disabled).toBe(true);
    act(() => {session.goTo("A3");});
    await user.click(await tableControl(view, user, "workbook-table-row-insertAfter"));
    await waitFor(() => expect(session.snapshot().workbook.tables[tableId].range.end.row).toBe(3));
    await closed(view);
    act(() => {session.goTo("A4");});
    const remove = await tableControl(view, user, "workbook-table-row-delete");
    expect(remove.disabled).toBe(false);
    await user.click(remove);
    await waitFor(() => expect(session.snapshot().workbook.tables[tableId].range.end.row).toBe(2));
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.tables[tableId].range.end.row).toBe(3);
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("Name");
  } finally {view.unmount(); session.dispose();}
});

it("keeps sort controls and the draft visible when execution fails", async () => {
  const {session, view} = await setup(), before = session.snapshot();
  const rejected = {...session, execute: vi.fn(session.execute).mockRejectedValueOnce(Error("Sort failed"))};
  view.rerender(tablePopover(rejected));
  try {
    fireEvent.click(view.getByRole("button", {name: "Sort"}));
    expect(await view.findByRole("alert")).toHaveProperty("textContent", "Error: Sort failed");
    expect(view.getByTestId("workbook-table-controls-trigger").getAttribute("aria-expanded")).toBe("true");
    expect(view.getByRole("combobox", {name: "Sort by 1"})).toBeTruthy();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  } finally {view.unmount(); session.dispose();}
});

it.each(["row", "column"] as const)("edits every selected table %s through the controls", async axis => {
  const {session, view, tableId} = await setup();
  try {
    const user = userEvent.setup();
    act(() => {session.goTo(axis === "row" ? "A2:B3" : "A1:B3");});
    const before = session.snapshot();
    if (axis === "column") expect((await tableControl(view, user, "workbook-table-column-delete")).disabled).toBe(true);
    await user.click(await tableControl(view, user, `workbook-table-${axis}-insertAfter`));
    await waitFor(() => expect(axis === "row" ? session.snapshot().workbook.tables[tableId].range.end.row : session.snapshot().workbook.tables[tableId].columns.length).toBe(4));
    expect(session.snapshot().selection.ranges).toEqual([axis === "row"
      ? {start: {row: 3, col: 0}, end: {row: 4, col: 1}}
      : {start: {row: 0, col: 2}, end: {row: 2, col: 3}}]);
    await closed(view);
    const inserted = session.snapshot(), remove = await tableControl(view, user, `workbook-table-${axis}-delete`);
    expect(remove.disabled).toBe(false);
    await user.click(remove);
    await waitFor(() => expect(axis === "row" ? session.snapshot().workbook.tables[tableId].range.end.row : session.snapshot().workbook.tables[tableId].columns.length).toBe(2));
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(inserted.workbook.document());
    expect(session.snapshot().selection).toEqual(inserted.selection);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().selection).toEqual(before.selection);
  } finally {view.unmount(); session.dispose();}
});

it("closes after a row edit succeeds, returning focus to the grid and leaving Escape to it", async () => {
  const session = createWorkbookSession({}, () => {}), returnFocusToGrid = vi.fn();
  await session.pasteText("Name\tAmount\nA\t2\nB\t3"); await session.createTableFromReference("A1:B3", true); session.goTo("A2");
  const view = render(tablePopover(session, returnFocusToGrid));
  try {
    const trigger = view.getByTestId("workbook-table-controls-trigger");
    fireEvent.click(trigger);
    fireEvent.click(view.getByTestId("workbook-table-row-insertAfter"));
    expect(returnFocusToGrid).toHaveBeenCalledTimes(1);
    await waitFor(() => expect(trigger.getAttribute("aria-expanded")).toBe("false"));
    expect(Object.values(session.snapshot().workbook.tables)[0]!.range.end.row).toBe(3);
    expect(fireEvent.keyDown(document.body, {key: "Escape"})).toBe(true);
  } finally {view.unmount(); session.dispose();}
});
