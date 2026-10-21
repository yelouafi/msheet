// @vitest-environment jsdom
// Backdrop rule for the dialogs migrated to the kit ModalDialog (docs/ui-shell.md, "Apply semantics"): a press on the
// backdrop closes confirmations and keeps form dialogs (and their drafts) open.
import {act, cleanup, fireEvent, render, type RenderResult} from "@testing-library/react";
import type {ReactElement} from "react";
import {afterEach, expect, it} from "vitest";
import {createWorkbookSession, getWorkbookToolbarMergeReadModel, type WorkbookSession} from "@msheet/session";
import {WorkbookCellShiftDialog} from "../WorkbookCellShiftDialog";
import {WorkbookCreateTableDialog} from "../WorkbookCreateTableControls";
import {WorkbookPasteSpecialDialog} from "../WorkbookPasteSpecialControls";
import {WorkbookMoveCopySheetDialog} from "../WorkbookMoveCopySheetDialog";
import {WorkbookDeleteSheetDialog} from "../WorkbookDeleteSheetDialog";
import {WorkbookMergeControls} from "../WorkbookMergeControls";
import {SheetTabColorDialogView} from "../SheetTabColorDialogView";
import {UnhideSheetDialogView} from "../UnhideSheetDialogView";

afterEach(cleanup);
const ignore = () => {};
const pressBackdrop = (view: RenderResult) => {
  const backdrop = view.getByRole("dialog").parentElement!;
  expect(backdrop.hasAttribute("data-modal-backdrop")).toBe(true);
  fireEvent.mouseDown(backdrop);
};

type Case = [name: string, dialogName: string, (session: WorkbookSession, onClose: () => void) => ReactElement];
const formDialogs: Case[] = [
  ["insert cells", "Insert cells", (session, onClose) => <WorkbookCellShiftDialog session={session} mode="insert" displayLanguage="en"
    onClose={onClose} returnFocusToGrid={ignore} onOutcome={ignore} onError={ignore} />],
  ["create table", "Create Table", (session, onClose) => <WorkbookCreateTableDialog session={session} displayLanguage="en" onError={ignore}
    returnFocusToGrid={ignore} onClose={onClose} />],
  ["paste special", "Paste special", (session, onClose) => <WorkbookPasteSpecialDialog session={session} displayLanguage="en" onOutcome={ignore}
    onError={ignore} returnFocusToGrid={ignore} onClose={onClose} />],
  ["move or copy", "Move or Copy", (session, onClose) => <WorkbookMoveCopySheetDialog session={session} sheetId="sheet-1" displayLanguage="en"
    onClose={onClose} onOutcome={ignore} onError={ignore} />],
  ["tab color", "Worksheet tab color", (_session, onClose) => <SheetTabColorDialogView model={{sheetName: "Sheet1"}} displayLanguage="en"
    onClose={onClose} onSubmit={() => true} />],
  ["unhide sheet", "Unhide worksheet", (_session, onClose) => <UnhideSheetDialogView hiddenSheets={[{id: "sheet-2", name: "Hidden"}]}
    displayLanguage="en" onClose={onClose} onSubmit={() => true} />],
];

it.each(formDialogs)("keeps the %s form dialog open on a backdrop press", (_name, dialogName, dialog) => {
  const session = createWorkbookSession({}, () => {});
  let closes = 0;
  const view = render(dialog(session, () => {closes += 1;}));
  expect(view.getByRole("dialog", {name: dialogName})).toBeTruthy();
  pressBackdrop(view);
  expect(closes).toBe(0);
  expect(view.getAllByRole("dialog")).toHaveLength(1);
  view.unmount(); session.dispose();
});

it("closes the delete-sheet confirmation on a backdrop press without deleting", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.createSheet("Budget");
  let closes = 0;
  const view = render(<WorkbookDeleteSheetDialog session={session} target={{sheetId: "sheet-2", name: "Budget"}} displayLanguage="en"
    onClose={() => {closes += 1;}} onOutcome={ignore} onError={ignore} />);
  expect(view.getByRole("dialog", {name: "Delete worksheet?"})).toBeTruthy();
  pressBackdrop(view);
  expect(closes).toBe(1);
  expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(["sheet-1", "sheet-2"]);
  view.unmount(); session.dispose();
});

it("closes the merge confirmation on a backdrop press without merging", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.pasteText("1\t2");
  const view = render(<WorkbookMergeControls session={session} displayLanguage="en" onOutcome={ignore} onError={ignore} returnFocusToGrid={ignore} />);
  fireEvent.click(view.getByRole("button", {name: "Merge cells"}));
  expect(view.getByRole("dialog", {name: "Merge cells"})).toBeTruthy();
  act(() => pressBackdrop(view));
  expect(view.queryByRole("dialog")).toBeNull();
  expect(getWorkbookToolbarMergeReadModel(session.snapshot()).hasMerge).toBe(false);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe("2");
  view.unmount(); session.dispose();
});
