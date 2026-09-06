// @vitest-environment jsdom
import { act, cleanup, fireEvent, render, waitFor, within } from "@testing-library/react";
import { afterEach, expect, it, vi } from "vitest";
import { createWorkbookSession, getWorkbookCreateTableReadModel, type WorkbookCreateTableResult } from "@msheet/session";
import { CreateTableDialogContent } from "../CreateTableDialog";
import { resetSpreadsheetStore } from "../../store/spreadsheet-store";
afterEach(cleanup);
it("awaits replacement table creation and closes only after the table and selection commit", async () => {
  resetSpreadsheetStore({persistence: null, displayLanguage: "en"});
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), close = vi.fn(), focus = vi.fn();
  const {container} = render(<CreateTableDialogContent onClose={close} returnFocusToGrid={focus} model={{
    viewModel: getWorkbookCreateTableReadModel(session.snapshot()),
    actions: {dispatchCommand: command => session.createTableFromReference(command.reference, command.hasHeaders)},
  }} />), ui = within(container);
  fireEvent.change(ui.getByTestId("create-table-range-input"), {target: {value: "B2:C4"}});
  fireEvent.click(ui.getByRole("button", {name: "OK"}));
  await waitFor(() => expect(close).toHaveBeenCalledTimes(1));
  expect(focus).toHaveBeenCalledTimes(1); expect(Object.keys(session.snapshot().workbook.tables)).toHaveLength(1);
  expect(session.snapshot().selection.activeCell).toEqual({row: 1, col: 1}); session.dispose();
});
it("prevents duplicate submissions and ignores a late failure after dismissal", async () => {
  resetSpreadsheetStore({persistence: null, displayLanguage: "en"});
  let settle!: (result: WorkbookCreateTableResult) => void;
  const pending = new Promise<WorkbookCreateTableResult>(resolve => {settle = resolve;}), dispatch = vi.fn(() => pending), close = vi.fn(), focus = vi.fn();
  const {container} = render(<CreateTableDialogContent onClose={close} returnFocusToGrid={focus} model={{
    viewModel: {initialRangeLabel: "=A1:B3"}, actions: {dispatchCommand: dispatch},
  }} />), ui = within(container);
  fireEvent.submit(ui.getByRole("dialog")); fireEvent.submit(ui.getByRole("dialog")); expect(dispatch).toHaveBeenCalledTimes(1);
  expect((ui.getByRole("button", {name: "OK"}) as HTMLButtonElement).disabled).toBe(true);
  fireEvent.click(ui.getByRole("button", {name: "Cancel"}));
  await act(async () => {settle({ok: false, code: "calculationLimit"}); await pending;});
  expect(close).toHaveBeenCalledTimes(1); expect(focus).toHaveBeenCalledTimes(1);
  expect(ui.queryByText(/selection exceeds the calculation limit/)).toBeNull();
});
it("shows asynchronous rejection and permits correcting the range", async () => {
  resetSpreadsheetStore({persistence: null, displayLanguage: "en"});
  const dispatch = vi.fn(async (): Promise<WorkbookCreateTableResult> => ({ok: false, code: "invalidTableRange"}));
  const {container} = render(<CreateTableDialogContent onClose={() => {}} returnFocusToGrid={() => {}} model={{
    viewModel: {initialRangeLabel: "=A1:B3"}, actions: {dispatchCommand: dispatch},
  }} />), ui = within(container);
  fireEvent.submit(ui.getByRole("dialog"));
  await waitFor(() => expect(ui.getByText("That range cannot be used for a table.")).toBeTruthy());
  expect((ui.getByRole("button", {name: "OK"}) as HTMLButtonElement).disabled).toBe(false);
  fireEvent.change(ui.getByTestId("create-table-range-input"), {target: {value: "C1:D3"}});
  expect(ui.queryByText("That range cannot be used for a table.")).toBeNull();
});
