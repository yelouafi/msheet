// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {WorkbookPasteSpecialControls} from "../WorkbookPasteSpecialControls";
afterEach(cleanup);
const id = "sheet-1";
async function fixture() {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("3\t=A1*2"); session.copySelection(); session.selectCell(id, {row: 3, col: 2});
  const onOutcome = vi.fn(), onError = vi.fn(), returnFocusToGrid = vi.fn();
  const view = render(<WorkbookPasteSpecialControls session={session} displayLanguage="en" onOutcome={onOutcome} onError={onError} returnFocusToGrid={returnFocusToGrid} />);
  return {session, view, onOutcome, onError, returnFocusToGrid};
}
it("applies transposed copied values and returns focus after closing", async () => {
  const {session, view, onOutcome, returnFocusToGrid} = await fixture();
  fireEvent.click(view.getByTestId("workbook-paste-special-open"));
  await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("workbook-paste-mode-values")));
  expect(view.getByText("Copy A1:B1 to C4:D4")).toBeTruthy();
  fireEvent.click(view.getByTestId("workbook-paste-transpose")); expect(view.getByText("Copy A1:B1 to C4:C5")).toBeTruthy(); fireEvent.click(view.getByTestId("workbook-paste-special-apply"));
  await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
  expect(session.snapshot().workbook.cell(id, {row: 4, col: 2})?.value).toEqual({kind: "number", value: 6});
  expect(session.snapshot().workbook.cell(id, {row: 4, col: 2})?.input).toBe("6");
  expect(onOutcome).toHaveBeenCalledTimes(1); await waitFor(() => expect(returnFocusToGrid).toHaveBeenCalledTimes(1));
  view.unmount(); session.dispose();
});
it("normalizes metadata options and applies source column widths", async () => {
  const {session, view} = await fixture();
  await act(async () => {
    await session.execute({kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [{index: 0, size: 144}]});
    session.goTo("A1:B1"); session.copySelection(); session.goTo("C4");
  });
  fireEvent.click(view.getByTestId("workbook-paste-special-open"));
  fireEvent.click(view.getByTestId("workbook-paste-operation-add")); fireEvent.click(view.getByTestId("workbook-paste-transpose"));
  fireEvent.click(view.getByTestId("workbook-paste-mode-column-width"));
  expect((view.getByTestId("workbook-paste-operation-none") as HTMLInputElement).checked).toBe(true);
  expect(view.getByTestId("workbook-paste-operation-add").matches(":disabled")).toBe(true);
  expect((view.getByTestId("workbook-paste-transpose") as HTMLInputElement).checked).toBe(false); expect(view.getByTestId("workbook-paste-transpose").matches(":disabled")).toBe(true);
  fireEvent.click(view.getByTestId("workbook-paste-special-apply")); await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
  expect(session.snapshot().workbook.document().sheets[id].columnWidths[2]).toBe(144);
  view.unmount(); session.dispose();
});
it("keeps a rejected dialog open and cancellation does not mutate the workbook", async () => {
  const {session, view, onError} = await fixture();
  await act(async () => {await session.execute({kind: "cells.merge", sheetId: id, range: {start: {row: 3, col: 2}, end: {row: 3, col: 3}}, mode: "all", coveredContent: "discard"});});
  const before = session.snapshot().workbook;
  fireEvent.click(view.getByTestId("workbook-paste-special-open")); fireEvent.click(view.getByTestId("workbook-paste-special-apply"));
  await waitFor(() => expect(view.getByRole("alert").textContent).toContain("merged"));
  expect(view.getByRole("dialog")).toBeTruthy(); expect(session.snapshot().workbook).toBe(before); expect(onError).not.toHaveBeenCalled();
  fireEvent.keyDown(document, {key: "Escape"}); await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
  expect(session.snapshot().workbook).toBe(before); view.unmount(); session.dispose();
});
it("disables controls when the clipboard is empty or the session is editing", async () => {
  const {session, view} = await fixture();
  act(() => session.clearClipboard()); expect(view.getByTestId("workbook-paste-special-open").matches(":disabled")).toBe(true);
  act(() => {session.copySelection(); session.beginEdit();}); expect(view.getByTestId("workbook-paste-special-open").matches(":disabled")).toBe(true);
  view.unmount(); session.dispose();
});

async function delayedFixture() {
  const state = await fixture();
  type Result = Awaited<ReturnType<typeof state.session.execute>>;
  let resolve!: (result: Result) => void;
  let reject!: (error: unknown) => void;
  const pending = new Promise<Result>((yes, no) => {resolve = yes; reject = no;});
  const execute = vi.fn<typeof state.session.execute>().mockImplementationOnce(() => pending)
    .mockImplementation(state.session.execute);
  state.view.rerender(<WorkbookPasteSpecialControls {...state} session={{...state.session, execute}} displayLanguage="en" />);
  fireEvent.click(state.view.getByTestId("workbook-paste-special-open"));
  await waitFor(() => expect(document.activeElement).toBe(state.view.getByTestId("workbook-paste-mode-values")));
  return {...state, execute, pending, resolve, reject};
}

it("submits once and keeps the dialog open while completion is pending", async () => {
  const {session, view, execute, pending, resolve, onOutcome, returnFocusToGrid} = await delayedFixture();
  fireEvent.submit(view.getByRole("dialog")); fireEvent.submit(view.getByRole("dialog"));
  expect(execute).toHaveBeenCalledTimes(1);
  expect(view.getByTestId("workbook-paste-special-apply").matches(":disabled")).toBe(true);
  fireEvent.keyDown(document, {key: "Escape"});
  expect(view.getByRole("dialog")).toBeTruthy();
  // Wait past the scheduled focus restoration from Escape before resolving.
  await act(async () => {await new Promise(done => requestAnimationFrame(done));});
  expect(returnFocusToGrid).not.toHaveBeenCalled();
  const result = await session.execute(execute.mock.calls[0][0]);
  await act(async () => {resolve(result); await pending;});
  await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
  expect(onOutcome).toHaveBeenCalledExactlyOnceWith(result);
  await waitFor(() => expect(returnFocusToGrid).toHaveBeenCalledTimes(1));
  view.unmount(); session.dispose();
});

it("reports a failed submission and allows a successful retry", async () => {
  const {session, view, reject, onError, onOutcome, returnFocusToGrid} = await delayedFixture();
  const before = session.snapshot().workbook, failure = new Error("Clipboard preparation failed");
  fireEvent.submit(view.getByRole("dialog"));
  await act(async () => {reject(failure);});
  expect(view.getByRole("alert").textContent).toContain(failure.message);
  expect(session.snapshot().workbook).toBe(before);
  expect(onError).toHaveBeenCalledExactlyOnceWith(failure);
  expect(onOutcome).not.toHaveBeenCalled(); expect(returnFocusToGrid).not.toHaveBeenCalled();
  fireEvent.submit(view.getByRole("dialog"));
  await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
  expect(session.snapshot().workbook.cell(id, {row: 3, col: 3})?.input).toBe("6");
  expect(onOutcome).toHaveBeenCalledTimes(1);
  view.unmount(); session.dispose();
});

it("ignores a pending failure after the controls unmount", async () => {
  const {session, view, reject, onError, onOutcome, returnFocusToGrid} = await delayedFixture();
  fireEvent.submit(view.getByRole("dialog")); view.unmount();
  await act(async () => {reject(new Error("Late failure"));});
  expect(onError).not.toHaveBeenCalled(); expect(onOutcome).not.toHaveBeenCalled();
  expect(returnFocusToGrid).not.toHaveBeenCalled(); session.dispose();
});

it.each(["values", "formula", "formats", "validation", "column-width"] as const)("dispatches the quick %s command without opening the dialog", async mode => {
  const state = await fixture(), {session, view, onOutcome, returnFocusToGrid} = state;
  const execute = vi.fn(session.execute);
  view.rerender(<WorkbookPasteSpecialControls {...state} session={{...session, execute}} displayLanguage="en" />);
  fireEvent.change(view.getByTestId("workbook-paste-special-quick"), {target: {value: mode}});
  await waitFor(() => expect(onOutcome).toHaveBeenCalledTimes(1));
  expect(execute).toHaveBeenCalledExactlyOnceWith({kind: "session.pasteSpecial", options: {mode, operation: "none", transpose: false, skipBlanks: false}});
  expect(onOutcome.mock.calls[0][0].status).not.toBe("rejected");
  expect(view.queryByRole("dialog")).toBeNull(); expect(returnFocusToGrid).toHaveBeenCalledTimes(1);
  expect((view.getByTestId("workbook-paste-special-quick") as HTMLSelectElement).value).toBe("");
  if (mode === "values") expect(session.snapshot().workbook.cell(id, {row: 3, col: 3})?.input).toBe("6");
  if (mode === "formula") expect(session.snapshot().workbook.cell(id, {row: 3, col: 3})?.input).toBe("=C4*2");
  view.unmount(); session.dispose();
});

it("shows quick-paste rejection and allows a later retry", async () => {
  const {session, view, onOutcome, returnFocusToGrid} = await fixture();
  await act(async () => {await session.execute({kind: "cells.merge", sheetId: id, range: {start: {row: 3, col: 2}, end: {row: 3, col: 3}}, mode: "all", coveredContent: "discard"});});
  const before = session.snapshot().workbook;
  fireEvent.change(view.getByTestId("workbook-paste-special-quick"), {target: {value: "values"}});
  await waitFor(() => expect(view.getByRole("alert").textContent).toContain("merged"));
  expect(session.snapshot().workbook).toBe(before); expect(returnFocusToGrid).not.toHaveBeenCalled();
  act(() => {session.goTo("E6");});
  fireEvent.change(view.getByTestId("workbook-paste-special-quick"), {target: {value: "values"}});
  await waitFor(() => expect(onOutcome).toHaveBeenCalledTimes(2));
  expect(view.queryByRole("alert")).toBeNull(); expect(returnFocusToGrid).toHaveBeenCalledTimes(1);
  expect(session.snapshot().workbook.cell(id, {row: 5, col: 5})?.input).toBe("6");
  view.unmount(); session.dispose();
});
