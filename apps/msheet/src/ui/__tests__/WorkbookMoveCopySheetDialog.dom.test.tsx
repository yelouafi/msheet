// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {WorkbookMoveCopySheetDialog} from "../WorkbookMoveCopySheetDialog";
afterEach(cleanup);
it("moves the captured sheet before a selected destination and undoes the move", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.createSheet("Middle"); await session.createSheet("Last");
  const onClose = vi.fn();
  const view = render(<WorkbookMoveCopySheetDialog session={session} sheetId="sheet-3" displayLanguage="en" onClose={onClose} onOutcome={() => {}} onError={() => {}} />);
  fireEvent.change(view.getByRole("combobox", {name: "Position"}), {target: {value: "sheet-2"}});
  act(() => session.activateSheet("sheet-1")); fireEvent.submit(view.getByRole("dialog")); fireEvent.submit(view.getByRole("dialog"));
  await waitFor(() => expect(onClose).toHaveBeenCalledOnce());
  expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(["sheet-1", "sheet-3", "sheet-2"]);
  await act(async () => {await session.undo();}); expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(["sheet-1", "sheet-2", "sheet-3"]);
  view.unmount(); session.dispose();
});
it("copies a single sheet with content to the chosen position", async () => {
  const session = createWorkbookSession({}, () => {}); await session.pasteText("42");
  const onClose = vi.fn();
  const view = render(<WorkbookMoveCopySheetDialog session={session} sheetId="sheet-1" displayLanguage="en" onClose={onClose} onOutcome={() => {}} onError={() => {}} />);
  expect((view.getByRole("checkbox", {name: "Create a copy"}) as HTMLInputElement).checked).toBe(true);
  fireEvent.change(view.getByRole("combobox", {name: "Position"}), {target: {value: "sheet-1"}});
  fireEvent.click(view.getByRole("button", {name: "Copy"}));
  await waitFor(() => expect(onClose).toHaveBeenCalledOnce());
  expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(["sheet-2", "sheet-1"]);
  expect(session.snapshot().workbook.cell("sheet-2", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 42});
  view.unmount(); session.dispose();
});
it("requires a new destination when the selected sheet disappears", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.createSheet("Middle"); await session.createSheet("Last");
  const onClose = vi.fn();
  const view = render(<WorkbookMoveCopySheetDialog session={session} sheetId="sheet-1" displayLanguage="en" onClose={onClose} onOutcome={() => {}} onError={() => {}} />);
  fireEvent.change(view.getByRole("combobox", {name: "Position"}), {target: {value: "sheet-2"}});
  await act(async () => {await session.execute({kind: "sheet.delete", sheetId: "sheet-2"});});
  expect((view.getByRole("button", {name: "Move"}) as HTMLButtonElement).disabled).toBe(true);
  fireEvent.submit(view.getByRole("dialog")); expect(onClose).not.toHaveBeenCalled();
  fireEvent.change(view.getByRole("combobox", {name: "Position"}), {target: {value: ""}});
  fireEvent.submit(view.getByRole("dialog")); await waitFor(() => expect(onClose).toHaveBeenCalledOnce());
  expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(["sheet-3", "sheet-1"]);
  view.unmount(); session.dispose();
});
it("says in one line why a single visible sheet can only be copied, and not once there is a second sheet", async () => {
  const session = createWorkbookSession({}, () => {});
  let view = render(<WorkbookMoveCopySheetDialog session={session} sheetId="sheet-1" displayLanguage="en" onClose={() => {}} onOutcome={() => {}} onError={() => {}} />);
  expect(view.getByTestId("sheet-move-copy-only-copy").textContent).toBe("This is the only visible sheet, so it can be copied but not moved.");
  expect(view.getAllByRole("option").map(option => option.textContent)).toEqual(["Before Sheet1", "At the end"]);
  view.unmount();
  await session.createSheet("Second");
  view = render(<WorkbookMoveCopySheetDialog session={session} sheetId="sheet-1" displayLanguage="en" onClose={() => {}} onOutcome={() => {}} onError={() => {}} />);
  expect(view.queryByTestId("sheet-move-copy-only-copy")).toBeNull();
  view.unmount(); session.dispose();
});
