// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {WorkbookDeleteSheetDialog} from "../WorkbookDeleteSheetDialog";
afterEach(cleanup);
it("deletes the confirmed target once even if the active sheet changes, and supports undo", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.createSheet("Budget"); await session.pasteText("42");
  const onClose = vi.fn(), onOutcome = vi.fn();
  const view = render(<WorkbookDeleteSheetDialog session={session} target={{sheetId: "sheet-2", name: "Budget"}} displayLanguage="en"
    onClose={onClose} onOutcome={onOutcome} onError={() => {}} />);
  expect(view.getByRole("dialog").textContent).toContain("Delete “Budget”? You can undo this action.");
  session.activateSheet("sheet-1");
  const button = view.getByRole("button", {name: "Delete sheet"}); fireEvent.click(button); fireEvent.click(button);
  await waitFor(() => expect(onClose).toHaveBeenCalledOnce()); expect(onOutcome).toHaveBeenCalledOnce();
  expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(["sheet-1"]);
  await session.undo(); expect(session.snapshot().workbook.cell("sheet-2", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 42});
  view.unmount(); session.dispose();
});
it("keeps the dialog open when deletion is rejected and Cancel makes no mutation", async () => {
  const session = createWorkbookSession({}, () => {}), onClose = vi.fn();
  const view = render(<WorkbookDeleteSheetDialog session={session} target={{sheetId: "sheet-1", name: "Sheet1"}} displayLanguage="en"
    onClose={onClose} onOutcome={() => {}} onError={() => {}} />);
  fireEvent.click(view.getByRole("button", {name: "Delete sheet"}));
  await waitFor(() => expect(view.getByRole("alert")).toBeDefined()); expect(onClose).not.toHaveBeenCalled();
  expect(session.snapshot().workbook.sheets).toHaveLength(1);
  fireEvent.click(within(view.getByRole("dialog")).getByRole("button", {name: "Cancel"})); expect(onClose).toHaveBeenCalledOnce();
  expect(session.snapshot().history.undoDepth).toBe(0); view.unmount(); session.dispose();
});
// lint-tests-disable spy-only: onClose being invoked exactly once is the contract
it("suppresses a second close after Escape during a pending deletion", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.createSheet("Budget");
  let release!: () => void;
  const original = session.execute;
  const delayed = {...session, execute: async (command: Parameters<typeof session.execute>[0]) => {await new Promise<void>(resolve => {release = resolve;}); return original(command);}};
  const onClose = vi.fn();
  const view = render(<WorkbookDeleteSheetDialog session={delayed} target={{sheetId: "sheet-2", name: "Budget"}} displayLanguage="en"
    onClose={onClose} onOutcome={() => {}} onError={() => {}} />);
  fireEvent.click(view.getByRole("button", {name: "Delete sheet"})); fireEvent.keyDown(document, {key: "Escape"});
  expect(onClose).toHaveBeenCalledOnce(); await act(async () => {release();});
  expect(onClose).toHaveBeenCalledOnce(); view.unmount(); session.dispose();
});
