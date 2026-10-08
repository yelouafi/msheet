import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion} from "../runtime";

it("expands only the small destination and restores the complete insertion in one history step", async () => {
  const session = createWorkbookSession({rows: 3, cols: 3}, error => {throw error;});
  try {
    expect(await session.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30")).toMatchObject({status: "committed"});
    session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
    await session.clearHistory();
    const before = session.snapshot(), insertion = createWorkbookPivotInsertion(session), model = insertion.read();
    try {
      if (!model.enabled) throw Error("Expected insertable source");
      expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});
    } finally {insertion.dispose();}
    const after = session.snapshot(), report = after.workbook.pivotReports()[0];
    expect(report.range).toEqual({start: {row: 0, col: 0}, end: {row: 3, col: 2}});
    expect(after.activeSheetId).toBe(report.sheetId);
    expect(after.workbook.sheet("sheet-1")).toEqual(before.workbook.sheet("sheet-1"));
    expect(after.workbook.sheet("sheet-1")).toMatchObject({rows: 3, columns: 3});
    expect(after.workbook.sheet(report.sheetId)).toMatchObject({rows: 4, columns: 3});
    expect(after.workbook.cell(report.sheetId, {row: 3, col: 1})?.value).toEqual({kind: "number", value: 5});
    expect(after.workbook.cell(report.sheetId, {row: 3, col: 2})?.value).toEqual({kind: "number", value: 50});
    expect(after.history.undoDepth).toBe(1);
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().activeSheetId).toBe(before.activeSheetId);
    expect(session.snapshot().selection).toEqual(before.selection);
    expect(session.snapshot().history.undoDepth).toBe(0);
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(session.snapshot().activeSheetId).toBe(after.activeSheetId);
    expect(session.snapshot().selection).toEqual(after.selection);
    expect(session.snapshot().history.undoDepth).toBe(1);
  } finally {session.dispose();}
});
