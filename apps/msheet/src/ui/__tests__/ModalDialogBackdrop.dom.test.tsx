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
import {WorkbookMergeConfirmation} from "../WorkbookMergeControls";
import {SheetTabColorDialogView} from "../SheetTabColorDialogView";
import {UnhideSheetDialogView} from "../UnhideSheetDialogView";
import {WorkbookNoteDialog} from "../WorkbookNoteDialog";
import {WorkbookHyperlinkDialog} from "../WorkbookHyperlinkDialog";
import {WorkbookRemoveDuplicatesDialog} from "../WorkbookRemoveDuplicatesDialog";
import {FillSeriesDialogView} from "../FillSeriesDialogView";
import {WorkbookCreatePivotDialog} from "../WorkbookCreatePivotDialog";
import {WorkbookProtectionDialog} from "../WorkbookProtectionDialog";
import {WorkbookSettingsDialog} from "../WorkbookSettingsDialog";
import {WorkbookTextToColumnsDialog} from "../WorkbookTextToColumnsDialog";
import {WorkbookColorThemeDialog} from "../WorkbookColorThemeDialog";
import {WorkbookDelimitedTextImportDialog} from "../WorkbookDelimitedTextImportDialog";
import {WorkbookLibraryDialog} from "../WorkbookLibraryDialog";
import {useState} from "react";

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
  ["create table", "Create table", (session, onClose) => <WorkbookCreateTableDialog session={session} displayLanguage="en" onError={ignore}
    returnFocusToGrid={ignore} onClose={onClose} />],
  ["paste special", "Paste special", (session, onClose) => <WorkbookPasteSpecialDialog session={session} displayLanguage="en" onOutcome={ignore}
    onError={ignore} returnFocusToGrid={ignore} onClose={onClose} />],
  ["move or copy", "Move or copy", (session, onClose) => <WorkbookMoveCopySheetDialog session={session} sheetId="sheet-1" displayLanguage="en"
    onClose={onClose} onOutcome={ignore} onError={ignore} />],
  ["tab color", "Sheet tab color", (_session, onClose) => <SheetTabColorDialogView model={{sheetName: "Sheet1"}} displayLanguage="en"
    onClose={onClose} onSubmit={() => true} />],
  ["unhide sheet", "Unhide sheet", (_session, onClose) => <UnhideSheetDialogView hiddenSheets={[{id: "sheet-2", name: "Hidden"}]}
    displayLanguage="en" onClose={onClose} onSubmit={() => true} />],
  ["note editor", "Add note · A1", (session, onClose) => <WorkbookNoteDialog session={session} mode="edit" displayLanguage="en"
    onClose={onClose} returnFocusToGrid={ignore} />],
  ["hyperlink", "Insert link", (session, onClose) => <WorkbookHyperlinkDialog session={session} displayLanguage="en"
    onClose={onClose} returnFocusToGrid={ignore} />],
  ["remove duplicates", "Remove duplicates", (session, onClose) => <WorkbookRemoveDuplicatesDialog session={session} displayLanguage="en"
    onClose={onClose} returnFocusToGrid={ignore} />],
  ["fill series", "Fill series", (_session, onClose) => <FillSeriesDialogView displayLanguage="en" onClose={onClose} onSubmit={() => true}
    viewModel={{defaultDirection: "down", defaultSeriesType: "number", step: 1, directionOptions: [{direction: "down", enabled: true}], rangeLabel: "A1:A4", enabled: true}} />],
  ["create pivot", "Create PivotTable", (session, onClose) => <WorkbookCreatePivotDialog session={session} displayLanguage="en"
    onClose={onClose} returnFocusToGrid={ignore} />],
  ["sheet protection", "Protect sheet · Sheet1", (session, onClose) => <WorkbookProtectionDialog session={session} mode="sheet" displayLanguage="en"
    onClose={onClose} returnFocusToGrid={ignore} />],
  ["cell locking", "Cell locking · Sheet1", (session, onClose) => <WorkbookProtectionDialog session={session} mode="cells" displayLanguage="en"
    onClose={onClose} returnFocusToGrid={ignore} />],
  ["settings", "Global settings", (session, onClose) => <WorkbookSettingsDialog session={session} displayLanguage="en" onDisplayLanguageChange={ignore}
    onClose={onClose} returnFocusToGrid={ignore} onError={ignore} />],
  ["text to columns", "Text to columns", (session, onClose) => <WorkbookTextToColumnsDialog session={session} displayLanguage="en"
    onClose={onClose} returnFocusToGrid={ignore} />],
  ["color themes", "Workbook color themes", (session, onClose) => <WorkbookColorThemeDialog session={session} displayLanguage="en"
    onClose={onClose} returnFocusToGrid={ignore} />],
  ["CSV import", "Import CSV/TSV", (_session, onClose) => <WorkbookDelimitedTextImportDialog name="people" sheetName="people" rows={[["Ada", "Linus"]]} delimiter="," onDelimiterChange={ignore} busy={false} error={null}
    displayLanguage="en" onImport={ignore} onCancel={onClose} />],
  // The library is a management view (rename drafts, confirmations): it closes only by Close or Escape, as before.
  ["workbook library", "Workbooks", (_session, onClose) => <WorkbookLibraryDialog displayLanguage="en" onClose={onClose} onNewWorkbook={ignore} onImport={ignore}
    library={{activeId: "active", list: async () => [], open: async () => {}, rename: async () => {}, duplicate: async () => {}, remove: async () => {},
      download: async () => {}, reloadSaved: async () => {}, saveAsNew: async () => {}}} />],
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
  expect(view.getByRole("dialog", {name: "Delete sheet?"})).toBeTruthy();
  pressBackdrop(view);
  expect(closes).toBe(1);
  expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(["sheet-1", "sheet-2"]);
  view.unmount(); session.dispose();
});

it("closes the read-only note view on a backdrop press without changing the note", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.execute({kind: "cells.annotate", sheetId: "sheet-1", writes: [{row: 0, col: 0, note: {author: "Ada", text: "Kept"}}]});
  const before = session.snapshot();
  let closes = 0;
  const view = render(<WorkbookNoteDialog session={session} mode="view" displayLanguage="en" onClose={() => {closes += 1;}} returnFocusToGrid={ignore} />);
  expect(view.getByRole("dialog", {name: "View note · A1"})).toBeTruthy();
  pressBackdrop(view);
  expect(closes).toBe(1);
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.note).toEqual({author: "Ada", text: "Kept"});
  view.unmount(); session.dispose();
});

it("keeps the note dialog open on a backdrop press after switching from view to edit", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.execute({kind: "cells.annotate", sheetId: "sheet-1", writes: [{row: 0, col: 0, note: {author: "Ada", text: "Kept"}}]});
  let closes = 0;
  const view = render(<WorkbookNoteDialog session={session} mode="view" displayLanguage="en" onClose={() => {closes += 1;}} returnFocusToGrid={ignore} />);
  fireEvent.click(view.getByRole("button", {name: "Edit note"}));
  fireEvent.change(view.getByLabelText("Note text"), {target: {value: "Draft"}});
  pressBackdrop(view);
  expect(closes).toBe(0);
  expect((view.getByLabelText("Note text") as HTMLTextAreaElement).value).toBe("Draft");
  view.unmount(); session.dispose();
});

it("closes the merge confirmation on a backdrop press without merging", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.pasteText("1\t2");
  session.goTo("A1:B1");
  // The confirmation the Format > Merge cells command opens when merging would discard covered content.
  const command = getWorkbookToolbarMergeReadModel(session.snapshot()).primary.discardCommand!;
  const Host = () => {
    const [open, setOpen] = useState(true);
    return open ? <WorkbookMergeConfirmation session={session} command={command} displayLanguage="en" onOutcome={ignore} onError={ignore} onClose={() => setOpen(false)} /> : null;
  };
  const view = render(<Host />);
  expect(view.getByRole("dialog", {name: "Merge cells"})).toBeTruthy();
  act(() => pressBackdrop(view));
  expect(view.queryByRole("dialog")).toBeNull();
  expect(getWorkbookToolbarMergeReadModel(session.snapshot()).hasMerge).toBe(false);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe("2");
  view.unmount(); session.dispose();
});
