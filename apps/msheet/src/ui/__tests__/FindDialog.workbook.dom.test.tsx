// @vitest-environment jsdom
import { act, cleanup, fireEvent, render, waitFor, within } from "@testing-library/react";
import { afterEach, expect, it, vi } from "vitest";
import { createWorkbookSession, executeWorkbookFindCommand, type WorkbookFindCommand, type WorkbookFindCommandResult } from "@msheet/session";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as permissions} from "@msheet/core/protection";
import { FindDialogContent } from "../FindDialogView";
afterEach(cleanup);
it("keeps the advanced ordinary match after a saved pivot Replace selects without writing", async () => {
  const sheetId = "sheet-1";
  const session = createWorkbookSession({rows: 30, cols: 10}, error => {throw error;});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Text"}, {row: 0, col: 1, input: "Date"}, {row: 0, col: 2, input: "Sales"},
      {row: 1, col: 0, input: "'2024"}, {row: 1, col: 1, input: "2024-01-01"}, {row: 1, col: 2, input: "10"},
      {row: 19, col: 6, input: "x2024"},
    ]})).status).toBe("committed");
    expect((await session.execute({kind: "pivot.create", name: "Years", sheetId, anchor: {row: 8, col: 4},
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 1}, end: {row: 1, col: 2}},
        fieldIds: ["date", "sales"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["date"], columnFieldIds: [], filters: [], dateGroupings: [{fieldId: "date", levels: ["year"]}],
        measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
    expect(session.snapshot().workbook.cell(sheetId, {row: 9, col: 4})?.value).toBe("2024");
    await session.clearHistory();
    const {container} = render(<FindDialogContent displayLanguage="en" onClose={() => {}} returnFocusToGrid={() => {}}
      model={{actions: {dispatchCommand: command => executeWorkbookFindCommand(session, command)}}} />), ui = within(container);
    fireEvent.change(ui.getByTestId("find-query-input"), {target: {value: "2024"}});
    fireEvent.click(ui.getByRole("button", {name: "Find all"}));
    await waitFor(() => expect(ui.getByTestId("find-results")).toBeTruthy());
    expect(within(ui.getByTestId("find-results")).getAllByRole("button")).toHaveLength(4);
    fireEvent.click(ui.getByRole("button", {name: /Sheet1!E10/}));
    await waitFor(() => expect(session.snapshot().selection.activeCell).toEqual({row: 9, col: 4}));
    fireEvent.click(ui.getByRole("button", {name: "Replace"}));
    fireEvent.change(ui.getByTestId("find-replacement-input"), {target: {value: "2026"}});
    const before = session.snapshot();
    fireEvent.submit(ui.getByRole("dialog"));
    await waitFor(() => expect(session.snapshot().selection.activeCell).toEqual({row: 19, col: 6}));
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toEqual({undoDepth: 0, redoDepth: 0});
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 0})?.value).toBe("2024");
    expect(session.snapshot().workbook.cell(sheetId, {row: 19, col: 6})?.value).toBe("x2024");
    fireEvent.submit(ui.getByRole("dialog"));
    await waitFor(() => expect(session.snapshot().workbook.cell(sheetId, {row: 19, col: 6})?.value).toBe("x2026"));
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 0})?.value).toBe("2024");
    expect(session.snapshot().workbook.cell(sheetId, {row: 9, col: 4})?.value).toBe("2024");
    expect(session.snapshot().history).toEqual({undoDepth: 1, redoDepth: 0});
  } finally {session.dispose();}
});

it("finds results, selects a result and awaits replacement through the actual dialog", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "old"}, {row: 2, col: 2, input: "old"}]});
  const {container} = render(<FindDialogContent displayLanguage="en" onClose={() => {}} returnFocusToGrid={() => {}} model={{actions: {
    dispatchCommand: command => executeWorkbookFindCommand(session, command),
  }}} />), ui = within(container);
  fireEvent.change(ui.getByTestId("find-query-input"), {target: {value: "old"}});
  fireEvent.click(ui.getByRole("button", {name: "Find all"}));
  await waitFor(() => expect(ui.getByTestId("find-results")).toBeTruthy());
  fireEvent.click(ui.getByRole("button", {name: /Sheet1!B2/}));
  await waitFor(() => expect(session.snapshot().selection.activeCell).toEqual({row: 1, col: 1}));
  fireEvent.click(ui.getByRole("button", {name: "Replace"}));
  fireEvent.change(ui.getByTestId("find-replacement-input"), {target: {value: "new"}});
  fireEvent.submit(ui.getByRole("dialog"));
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 1})?.input).toBe("new"));
  expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 2}); session.dispose();
});
it("ignores late query results after criteria changes and blocks duplicate requests", async () => {
  let settle!: (value: unknown) => void;
  const promise = new Promise<unknown>(resolve => {settle = resolve;}), dispatch = vi.fn(() => promise);
  const port = async <T extends WorkbookFindCommand,>(_command: T): Promise<WorkbookFindCommandResult<T>> => await dispatch() as WorkbookFindCommandResult<T>;
  const {container} = render(<FindDialogContent displayLanguage="en" onClose={() => {}} returnFocusToGrid={() => {}} model={{actions: {dispatchCommand: port}}} />), ui = within(container);
  fireEvent.change(ui.getByTestId("find-query-input"), {target: {value: "old"}});
  fireEvent.submit(ui.getByRole("dialog")); fireEvent.submit(ui.getByRole("dialog")); expect(dispatch).toHaveBeenCalledTimes(1);
  fireEvent.change(ui.getByTestId("find-query-input"), {target: {value: "new"}});
  await act(async () => {settle({ok: false, code: "noMatch"}); await promise;});
  expect(ui.queryByText("No matching cells found.")).toBeNull();
  expect((ui.getByRole("button", {name: "Find next"}) as HTMLButtonElement).disabled).toBe(false);
});
it("renders replacement runtime errors and ignores settlements after closing", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10, calculationLimits: {maxExpressionSteps: 2}}, () => {});
  const close = vi.fn(), focus = vi.fn();
  const {container} = render(<FindDialogContent displayLanguage="en" onClose={close} returnFocusToGrid={focus} model={{actions: {
    dispatchCommand: command => executeWorkbookFindCommand(session, command),
  }}} />), ui = within(container);
  fireEvent.change(ui.getByTestId("find-query-input"), {target: {value: "long"}});
  fireEvent.click(ui.getByRole("button", {name: "Find all"}));
  await waitFor(() => expect(ui.getByText(/selection exceeds the calculation limit/)).toBeTruthy());
  fireEvent.submit(ui.getByRole("dialog")); fireEvent.keyDown(document, {key: "Escape"});
  // The card returns focus on the frame after it closes.
  await act(async () => {await new Promise(done => requestAnimationFrame(done));}); expect(close).toHaveBeenCalledTimes(1); expect(focus).toHaveBeenCalledTimes(1); session.dispose();
});

it("does not reclaim browser focus after a delayed result when the user leaves the panel", async () => {
  let settle!: (value: unknown) => void;
  const promise = new Promise<unknown>(resolve => {settle = resolve;});
  const dispatchCommand = async <T extends WorkbookFindCommand,>(_command: T): Promise<WorkbookFindCommandResult<T>> => await promise as WorkbookFindCommandResult<T>;
  const {container} = render(<><button data-testid="outside">Outside</button><FindDialogContent displayLanguage="en" onClose={() => {}} returnFocusToGrid={() => {}}
    model={{actions: {dispatchCommand}}} /></>), ui = within(container);
  fireEvent.change(ui.getByTestId("find-query-input"), {target: {value: "old"}});
  fireEvent.submit(ui.getByRole("dialog")); ui.getByTestId("outside").focus();
  await act(async () => {settle({ok: false, code: "noMatch"}); await promise;});
  expect(document.activeElement).toBe(ui.getByTestId("outside"));
  expect(ui.queryByText("No matching cells found.")).toBeNull();
});

it("stays open on an Escape that ends an IME composition and closes on a plain Escape", () => {
  const close = vi.fn();
  const {container} = render(<FindDialogContent displayLanguage="en" onClose={close} returnFocusToGrid={() => {}}
    model={{actions: {dispatchCommand: async () => { throw new Error("not dispatched"); }}}} />), ui = within(container);
  const input = ui.getByTestId("find-query-input");
  fireEvent.keyDown(input, {key: "Escape", isComposing: true});
  fireEvent.keyDown(input, {key: "Escape", keyCode: 229});
  expect(close.mock.calls).toEqual([]);
  fireEvent.keyDown(input, {key: "Escape"});
  expect(close.mock.calls).toEqual([[]]);
});

it("Replace skips locked matches and shows protection after the unlocked match is exhausted", async () => {
  const sheetId = "sheet-1", session = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;});
  try {
    expect((await session.pasteText("old\nold\nold")).status).toBe("committed");
    session.goTo("A3"); expect((await session.formatSelection({locked: false})).status).toBe("committed");
    expect((await session.execute({kind: "sheet.protect", sheetId, definition: {permissions}})).status).toBe("committed");
    session.goTo("A1"); await session.clearHistory();
    const {container} = render(<FindDialogContent displayLanguage="en" initialMode="replace" onClose={() => {}} returnFocusToGrid={() => {}}
      model={{actions: {dispatchCommand: command => executeWorkbookFindCommand(session, command)}}} />), ui = within(container);
    fireEvent.change(ui.getByTestId("find-query-input"), {target: {value: "old"}});
    fireEvent.change(ui.getByTestId("find-replacement-input"), {target: {value: "new"}});
    fireEvent.submit(ui.getByRole("dialog"));
    await waitFor(() => expect(session.snapshot().workbook.cell(sheetId, {row: 2, col: 0})?.value).toBe("new"));
    expect([0, 1].map(row => session.snapshot().workbook.cell(sheetId, {row, col: 0})?.value)).toEqual(["old", "old"]);
    const before = session.snapshot();
    fireEvent.submit(ui.getByRole("dialog"));
    await waitFor(() => expect(ui.getByText("Matching cells are locked on a protected sheet.")).toBeTruthy());
    expect(session.snapshot()).toBe(before);
    expect(before.history).toEqual({undoDepth: 1, redoDepth: 0});
  } finally {session.dispose();}
});

it.each(["en", "fr"] as const)("Replace All protection rejection uses the %s protected-sheet message", async displayLanguage => {
  const sheetId = "sheet-1", session = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;});
  try {
    expect((await session.pasteText("old")).status).toBe("committed");
    expect((await session.execute({kind: "sheet.protect", sheetId, definition: {permissions}})).status).toBe("committed");
    await session.clearHistory(); const before = session.snapshot();
    const {container} = render(<FindDialogContent displayLanguage={displayLanguage} initialMode="replace" onClose={() => {}} returnFocusToGrid={() => {}}
      model={{actions: {dispatchCommand: command => executeWorkbookFindCommand(session, command)}}} />), ui = within(container);
    fireEvent.change(ui.getByTestId("find-query-input"), {target: {value: "old"}});
    fireEvent.change(ui.getByTestId("find-replacement-input"), {target: {value: "new"}});
    fireEvent.click(ui.getByRole("button", {name: displayLanguage === "en" ? "Replace all" : "Remplacer tout"}));
    await waitFor(() => expect(ui.getByText(displayLanguage === "en" ? "Matching cells are locked on a protected sheet."
      : "Les cellules correspondantes sont verrouillées sur une feuille protégée.")).toBeTruthy());
    expect(session.snapshot()).toBe(before);
  } finally {session.dispose();}
});
