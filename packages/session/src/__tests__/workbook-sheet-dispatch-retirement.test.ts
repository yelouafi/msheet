import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, getWorkbookSheetManagementReadModel, getWorkbookSheetTabsReadModel, type WorkbookSessionCommand} from "../runtime";

it("creates, renames, moves, activates and removes sheets through current commands and tab reads", async () => {
  const session = createWorkbookSession({rows: 12, cols: 8}, error => {throw error;});
  try {
    const tabs = () => getWorkbookSheetTabsReadModel(session.snapshot());
    expect(tabs()).toMatchObject({activeSheetId: "sheet-1", sheetTabs: [{id: "sheet-1", name: "Sheet1"}]});
    session.copySelection(); expect(session.snapshot().clipboardOverlayVisible).toBe(true);
    expect((await session.createSheet(tabs().suggestedNewSheetName)).status).toBe("committed");
    expect(session.snapshot().clipboardOverlayVisible).toBe(false);
    expect(tabs()).toMatchObject({activeSheetId: "sheet-2", sheetTabs: [{id: "sheet-1", name: "Sheet1"}, {id: "sheet-2", name: "Sheet2"}]});
    const rename = getWorkbookSheetManagementReadModel(session.snapshot())!.renameCommand;
    expect((await session.execute({...rename, name: "Planning"})).status).toBe("committed");
    expect(tabs().sheetTabs[1]).toEqual({id: "sheet-2", name: "Planning"});
    expect(session.snapshot().workbook.sheet("sheet-2").name).toBe("Planning");
    await session.createSheet(tabs().suggestedNewSheetName);
    await session.moveSheetBefore("sheet-3", "sheet-1");
    expect(tabs().sheetTabs.map(sheet => sheet.id)).toEqual(["sheet-3", "sheet-1", "sheet-2"]);
    session.activateSheet("sheet-1"); expect(tabs().activeSheetId).toBe("sheet-1");
    session.copySelection(); const clipboard = session.snapshot().clipboard;
    const remove = getWorkbookSheetManagementReadModel(session.snapshot(), "sheet-2")!.deleteCommand!;
    expect((await session.execute(remove)).status).toBe("committed");
    expect(tabs().sheetTabs.map(sheet => sheet.id)).toEqual(["sheet-3", "sheet-1"]);
    expect(session.snapshot().clipboardOverlayVisible).toBe(false); expect(session.snapshot().clipboard).toBe(clipboard);
    const before = session.snapshot();
    expect(() => session.activateSheet("sheet-2")).toThrow(); expect(session.snapshot()).toBe(before);
  } finally {session.dispose();}
});

it.each([
  {kind: "sheet.rename", sheetId: "sheet-1", name: 42},
  {kind: "sheet.rename", sheetId: 1, name: "Invalid"},
  {kind: "sheet.moveBefore", sheetId: "sheet-1", beforeSheetId: 1.5},
])("rejects malformed sheet descriptors without mutation: $kind / $sheetId", async command => {
  const session = createWorkbookSession({rows: 12, cols: 8}, error => {throw error;});
  try {
    session.copySelection(); const before = session.snapshot();
    expect((await session.execute(command as unknown as WorkbookSessionCommand)).status).toBe("rejected");
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().selection).toEqual(before.selection);
    expect(session.snapshot().clipboard).toBe(before.clipboard); expect(session.snapshot().clipboardOverlayVisible).toBe(true);
  } finally {session.dispose();}
});
