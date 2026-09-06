// @vitest-environment jsdom
import { cleanup, fireEvent, render, within } from "@testing-library/react";
import { afterEach, expect, it, vi } from "vitest";
import { createWorkbookSession, executeWorkbookGoToCommand, getWorkbookGoToReadModel } from "@msheet/session";
import { GoToDialogContent, GoToDialog } from "../GoToDialog";
import { resetSpreadsheetStore } from "../../store/spreadsheet-store";
import { getSpreadsheetRuntime } from "../../store/spreadsheet-runtime";

afterEach(cleanup);
function show(session: ReturnType<typeof createWorkbookSession>) {
  const close = vi.fn(), focus = vi.fn();
  const rendered = render(<GoToDialogContent onClose={close} returnFocusToGrid={focus} model={{
    viewModel: getWorkbookGoToReadModel(session.snapshot()),
    actions: {dispatchCommand: command => executeWorkbookGoToCommand(session, command)},
  }} />);
  return {ui: within(rendered.container), close, focus};
}
it("navigates the replacement session from an actual dialog named-target button", async () => {
  resetSpreadsheetStore({persistence: null, displayLanguage: "en"});
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "name.setRange", name: "Destination", sheetId: "sheet-1", start: {row: 3, col: 4}, end: {row: 3, col: 4}});
  const {ui, close, focus} = show(session), before = session.snapshot();
  fireEvent.click(ui.getByRole("button", {name: "Destination"}));
  expect(session.snapshot().selection.activeCell).toEqual({row: 3, col: 4});
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toBe(before.history);
  expect(close).toHaveBeenCalledTimes(1); expect(focus).toHaveBeenCalledTimes(1);
  session.dispose();
});
it("submits special selection to the replacement session and presents calculation limits without closing", () => {
  resetSpreadsheetStore({persistence: null, displayLanguage: "en"});
  const session = createWorkbookSession({rows: 10, cols: 10, calculationLimits: {maxMaterializedCells: 1}}, () => {});
  session.beginEdit("keep"); const before = session.snapshot(), {ui, close, focus} = show(session);
  fireEvent.click(ui.getByRole("button", {name: "Special..."}));
  fireEvent.click(ui.getByRole("radio", {name: "Blanks"}));
  fireEvent.click(within(ui.getByRole("dialog", {name: "Go To Special"})).getByRole("button", {name: "OK"}));
  expect(ui.getByText(/selection exceeds the calculation limit/)).toBeTruthy();
  expect(session.snapshot()).toBe(before); expect(close).not.toHaveBeenCalled(); expect(focus).not.toHaveBeenCalled();
  session.dispose();
});
it("keeps the production wrapper connected to its current session", () => {
  resetSpreadsheetStore({persistence: null, rows: 10, cols: 10, displayLanguage: "en"});
  const close = vi.fn(), {container} = render(<GoToDialog onClose={close} />), ui = within(container);
  fireEvent.change(ui.getByRole("textbox", {name: "Reference"}), {target: {value: "C4"}});
  fireEvent.click(ui.getByRole("button", {name: "OK"}));
  expect(getSpreadsheetRuntime().session.getState().selection.activeCell).toEqual({row: 3, col: 2});
  expect(close).toHaveBeenCalledTimes(1);
});
