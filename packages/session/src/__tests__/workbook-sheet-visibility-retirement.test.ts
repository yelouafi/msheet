import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookSheetTabsReadModel, getWorkbookSheetManagementReadModel, getWorkbookMoveCopySheetReadModel} from "../runtime";
const create = () => createWorkbookSession({rows: 12, cols: 8}, error => {throw error;});
it("hides sheets with a visible recovery path and preserves cross-sheet values and exact history", async () => {
  const session = create();
  try {
    await session.execute({kind: "sheet.rename", sheetId: "sheet-1", name: "Inputs"});
    await session.pasteText("Value\n42"); await session.createSheet("Report"); await session.pasteText("Value\n=Inputs!A2"); await session.createSheet("Notes");
    expect((await session.execute(getWorkbookSheetManagementReadModel(session.snapshot())!.hideCommand!)).status).toBe("committed");
    expect(session.snapshot().activeSheetId).toBe("sheet-2");
    const read = () => getWorkbookSheetTabsReadModel(session.snapshot());
    expect(read().sheetTabs.map(sheet => sheet.id)).toEqual(["sheet-1", "sheet-2"]);
    expect(read()).toMatchObject({canHideSheet: true, hiddenSheets: [{id: "sheet-3", name: "Notes"}]});
    session.goTo("A1:A2");
    const insertion = createWorkbookPivotInsertion(session);
    try {expect(insertion.read()).toMatchObject({enabled: true, destinations: [{id: "sheet-1"}, {id: "sheet-2"}]});} finally {insertion.dispose();}
    const beforeActivation = session.snapshot();
    expect(() => session.activateSheet("sheet-3")).toThrow(); expect(session.snapshot()).toBe(beforeActivation);
    expect(session.snapshot().workbook.cell("sheet-2", {row: 1, col: 0})?.value).toEqual({kind: "number", value: 42});
    await session.execute(getWorkbookSheetManagementReadModel(session.snapshot(), "sheet-1")!.hideCommand!);
    expect(read()).toMatchObject({canHideSheet: false, hiddenSheets: [{id: "sheet-1", name: "Inputs"}, {id: "sheet-3", name: "Notes"}]});
    const before = session.snapshot(), management = getWorkbookSheetManagementReadModel(before)!;
    expect(management.hideCommand).toBeNull(); expect(management.deleteCommand).toBeNull();
    for (const command of [{kind: "sheet.setVisibility" as const, sheetId: "sheet-2", visibility: "hidden" as const}, {kind: "sheet.delete" as const, sheetId: "sheet-2"}]) {
      expect((await session.execute(command)).status).toBe("rejected"); expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
    }
    const unhide = management.hiddenSheets.find(sheet => sheet.id === "sheet-1")!.command;
    expect((await session.execute(unhide)).status).toBe("committed"); const after = session.snapshot();
    expect(read().sheetTabs.map(sheet => sheet.id)).toEqual(["sheet-1", "sheet-2"]);
    expect(read().hiddenSheets).toEqual([{id: "sheet-3", name: "Notes"}]);
    expect((await session.execute(unhide)).status).toBe("unchanged"); expect(session.snapshot().history).toEqual(after.history);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(session.snapshot().selection).toEqual(before.selection);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {session.dispose();}
});
it("moves visible tabs past hidden owners using identity-based destinations", async () => {
  const session = create();
  try {
    await session.createSheet("Sheet2"); await session.createSheet("Sheet3");
    await session.execute({kind: "sheet.setVisibility", sheetId: "sheet-1", visibility: "hidden"});
    const move = getWorkbookMoveCopySheetReadModel(session.snapshot(), "sheet-3")!;
    expect(move).toMatchObject({canMove: true, defaultTargetIndex: 0, positions: [{beforeSheetId: "sheet-2", targetIndex: 1}, {beforeSheetId: "sheet-3", targetIndex: 2}, {targetIndex: 3}]});
    const before = session.snapshot();
    expect((await session.execute(move.defaultMoveCommand)).status).toBe("committed");
    const after = session.snapshot();
    expect(after.workbook.sheets.map(sheet => sheet.id)).toEqual(["sheet-1", "sheet-3", "sheet-2"]);
    expect(getWorkbookSheetTabsReadModel(after).sheetTabs.map(sheet => sheet.id)).toEqual(["sheet-3", "sheet-2"]);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    await session.execute({kind: "sheet.setVisibility", sheetId: "sheet-1", visibility: "visible"});
    await session.execute({kind: "sheet.setVisibility", sheetId: "sheet-3", visibility: "hidden"});
    const first = getWorkbookSheetManagementReadModel(session.snapshot(), "sheet-1")!;
    expect(first.moveLeftCommand).toBeNull();
    expect(getWorkbookMoveCopySheetReadModel(session.snapshot(), "sheet-1")!.positions.some(position => position.beforeSheetId === "sheet-3")).toBe(false);
    expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(["sheet-1", "sheet-3", "sheet-2"]);
  } finally {session.dispose();}
});
