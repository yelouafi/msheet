// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession, type WorkbookCreateTableResult, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookCreateTableDialog} from "../WorkbookCreateTableControls";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Create Table must not load the legacy store.");});
const sessions: WorkbookSession[] = [], onError = vi.fn();
const createSession = () => {const session = createWorkbookSession({rows: 10, cols: 10}, onError); sessions.push(session); return session;};
afterEach(() => {cleanup(); for (const session of sessions.splice(0)) session.dispose(); expect(onError).not.toHaveBeenCalled(); onError.mockClear();});
it("awaits table creation and closes only after the table and selection commit", async () => {
  const session = createSession(), focus = vi.fn(), before = session.snapshot();
  const close = vi.fn(() => {
    expect(Object.keys(session.snapshot().workbook.tables)).toHaveLength(1);
    expect(session.snapshot().selection.activeCell).toEqual({row: 1, col: 1});
  });
  const {container} = render(<WorkbookCreateTableDialog session={session} displayLanguage="en" onError={onError} onClose={close} returnFocusToGrid={focus} />), ui = within(container);
  fireEvent.change(ui.getByTestId("workbook-create-table-range"), {target: {value: "B2:C4"}});
  fireEvent.click(ui.getByRole("button", {name: "OK"}));
  await waitFor(() => expect(close).toHaveBeenCalledTimes(1));
  await waitFor(() => expect(focus).toHaveBeenCalledTimes(1));
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
  const after = session.snapshot().workbook.document();
  await act(async () => {await session.undo();}); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  await act(async () => {await session.redo();}); expect(session.snapshot().workbook.document()).toEqual(after);
});
it("prevents duplicate submissions and ignores a late failure after dismissal", async () => {
  const session = createSession(), before = session.snapshot();
  let settle!: (result: WorkbookCreateTableResult) => void;
  const pending = new Promise<WorkbookCreateTableResult>(resolve => {settle = resolve;}), dispatch = vi.fn(() => pending), close = vi.fn(), focus = vi.fn();
  const {container} = render(<WorkbookCreateTableDialog session={{...session, createTableFromReference: dispatch}} displayLanguage="en" onError={onError} onClose={close} returnFocusToGrid={focus} />), ui = within(container);
  fireEvent.submit(ui.getByRole("dialog")); fireEvent.submit(ui.getByRole("dialog")); expect(dispatch).toHaveBeenCalledTimes(1);
  expect((ui.getByRole("button", {name: "OK"}) as HTMLButtonElement).disabled).toBe(true);
  fireEvent.click(ui.getByRole("button", {name: "Cancel"}));
  await act(async () => {settle({ok: false, code: "calculationLimit"}); await pending;});
  expect(close).toHaveBeenCalledTimes(1); await waitFor(() => expect(focus).toHaveBeenCalledTimes(1));
  expect(ui.queryByText(/selection exceeds the calculation limit/)).toBeNull();
  expect(session.snapshot()).toBe(before);
});
it("shows asynchronous rejection and permits correcting the range and retrying", async () => {
  const session = createSession(), before = session.snapshot(), close = vi.fn(), focus = vi.fn();
  const dispatch = vi.fn().mockResolvedValueOnce({ok: false, code: "invalidTableRange"})
    .mockImplementation((reference: string, hasHeaders: boolean) => session.createTableFromReference(reference, hasHeaders));
  const {container} = render(<WorkbookCreateTableDialog session={{...session, createTableFromReference: dispatch}} displayLanguage="en" onError={onError} onClose={close} returnFocusToGrid={focus} />), ui = within(container);
  fireEvent.submit(ui.getByRole("dialog"));
  await waitFor(() => expect(ui.getByText("That range cannot be used for a table.")).toBeTruthy());
  expect((ui.getByRole("button", {name: "OK"}) as HTMLButtonElement).disabled).toBe(false);
  expect(session.snapshot()).toBe(before); expect(close).not.toHaveBeenCalled();
  fireEvent.change(ui.getByTestId("workbook-create-table-range"), {target: {value: "C1:D3"}});
  expect(ui.queryByText("That range cannot be used for a table.")).toBeNull();
  fireEvent.submit(ui.getByRole("dialog"));
  await waitFor(() => expect(close).toHaveBeenCalledTimes(1));
  // The dialog submits with its owner sheet, so a reference to another sheet is rejected.
  expect(dispatch).toHaveBeenLastCalledWith("C1:D3", true, "sheet-1");
  await waitFor(() => expect(focus).toHaveBeenCalledTimes(1));
  expect(Object.keys(session.snapshot().workbook.tables)).toHaveLength(1);
  expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 2});
});
