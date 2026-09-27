import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, getWorkbookMoveCopySheetReadModel} from "../runtime";
import type {WorkbookSession} from "../runtime";

async function verifyHistory(session: WorkbookSession, command: () => Promise<{status: string}>) {
  const before = session.snapshot();
  expect((await command()).status).toBe("committed");
  const after = session.snapshot();
  expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  await session.undo();
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(session.snapshot().activeSheetId).toBe(before.activeSheetId);
  expect(session.snapshot().selection).toEqual(before.selection);
  await session.redo();
  expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  expect(session.snapshot().activeSheetId).toBe(after.activeSheetId);
  expect(session.snapshot().selection).toEqual(after.selection);
}

it("records sheet creation, move, rename and removal as exact one-step history", async () => {
  const session = createWorkbookSession({rows: 12, cols: 8}, error => {throw error;});
  try {
    await verifyHistory(session, () => session.createSheet("Sheet2"));
    await verifyHistory(session, () => session.createSheet("Sheet3"));
    await verifyHistory(session, () => session.moveSheetBefore("sheet-3", "sheet-1"));
    expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(["sheet-3", "sheet-1", "sheet-2"]);
    await verifyHistory(session, () => session.execute({kind: "sheet.rename", sheetId: "sheet-2", name: "Input"}));
    expect(session.snapshot().workbook.sheet("sheet-2").name).toBe("Input");
    await verifyHistory(session, () => session.execute({kind: "sheet.delete", sheetId: "sheet-2"}));
    expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(["sheet-3", "sheet-1"]);
  } finally {session.dispose();}
});

it("copies sheet values and names through move/copy descriptors with exact history", async () => {
  const session = createWorkbookSession({rows: 12, cols: 8}, error => {throw error;});
  try {
    expect(getWorkbookMoveCopySheetReadModel(session.snapshot(), "sheet-1")).toMatchObject({
      canMove: false, defaultTargetIndex: 1, sheetId: "sheet-1", sheetName: "Sheet1",
      positions: [{beforeSheetId: "sheet-1", beforeSheetName: "Sheet1", targetIndex: 0}, {targetIndex: 1}],
    });
    await session.execute({kind: "sheet.rename", sheetId: "sheet-1", name: "Budget"});
    await session.pasteText("42");
    await session.createSheet("Planning");
    const model = getWorkbookMoveCopySheetReadModel(session.snapshot(), "sheet-1")!;
    expect(model).toMatchObject({canMove: true, defaultTargetIndex: 2, sheetId: "sheet-1", sheetName: "Budget",
      positions: [{beforeSheetId: "sheet-1", beforeSheetName: "Budget", targetIndex: 0}, {beforeSheetId: "sheet-2", beforeSheetName: "Planning", targetIndex: 1}, {targetIndex: 2}]});
    await verifyHistory(session, () => session.execute(model.positions[1].copyCommand));
    const copiedId = session.snapshot().activeSheetId;
    expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(["sheet-1", copiedId, "sheet-2"]);
    expect(session.snapshot().workbook.sheet(copiedId).name).toBe("Budget (2)");
    expect(session.snapshot().workbook.cell(copiedId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 42});
    const move = getWorkbookMoveCopySheetReadModel(session.snapshot(), "sheet-2")!;
    await verifyHistory(session, () => session.execute(move.positions[0].moveCommand));
    expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(["sheet-2", "sheet-1", copiedId]);
    const copy = getWorkbookMoveCopySheetReadModel(session.snapshot(), "sheet-2")!;
    await verifyHistory(session, () => session.execute(copy.positions.at(-1)!.copyCommand));
    const planningId = session.snapshot().activeSheetId;
    expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(["sheet-2", "sheet-1", copiedId, planningId]);
    expect(session.snapshot().workbook.sheet(planningId).name).toBe("Planning (2)");
    const before = session.snapshot();
    expect((await session.moveSheetBefore("sheet-1", copiedId)).status).toBe("unchanged");
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().selection).toEqual(before.selection);
  } finally {session.dispose();}
});
