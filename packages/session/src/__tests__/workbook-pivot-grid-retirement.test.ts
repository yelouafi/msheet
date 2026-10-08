import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must not load the legacy workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use the current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookCellReadModel, getWorkbookCellReadModels} from "../runtime";
it("exposes generated Pivot cells and their header/body style through current grid reads", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    await session.pasteText("Region\tSales\nNorth\t10\nSouth\t20"); session.goTo("A1");
    const insertion = createWorkbookPivotInsertion(session);
    try {expect((await insertion.submit({name: "Sales report", destination: {kind: "newSheet", name: "Report"}, initialFieldPlacement: "automatic"})).status).toBe("committed");}
    finally {insertion.dispose();}
    const snapshot = session.snapshot();
    expect(snapshot.workbook.cell(snapshot.activeSheetId, {row: 0, col: 0})?.value).toBe("Region");
    expect(getWorkbookCellReadModel(snapshot, {row: 0, col: 0}).cell?.value).toBe("Region");
    const cells = getWorkbookCellReadModels(snapshot, {topLeft: {row: 0, col: 0}, bottomRight: {row: 3, col: 1}});
    expect(cells).toHaveLength(8); expect(cells.every(model => model.cell !== undefined)).toBe(true);
    expect(getWorkbookCellReadModel(snapshot, {row: 0, col: 1}).pivotTableStyle).toMatchObject({styleId: "lightGreen", role: "measureHeader", bodyRowIndex: -1, dataColumnIndex: 0});
    expect(getWorkbookCellReadModel(snapshot, {row: 1, col: 1}).pivotTableStyle).toMatchObject({styleId: "lightGreen", role: "value", bodyRowIndex: 0, dataColumnIndex: 0, bandedRows: true, bandedColumns: false});
    expect(cells[1].pivotTableStyle).toEqual(getWorkbookCellReadModel(snapshot, {row: 0, col: 1}).pivotTableStyle);
    expect(cells[3].pivotTableStyle).toEqual(getWorkbookCellReadModel(snapshot, {row: 1, col: 1}).pivotTableStyle);
  } finally {session.dispose();}
});

it("resolves covered merge reads to the stored anchor and emits one batch entry", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    const sheetId = session.snapshot().activeSheetId;
    await session.pasteText("merge");
    expect((await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, mode: "all", coveredContent: "reject"})).status).toBe("committed");
    const snapshot = session.snapshot(), bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 1}};
    expect(snapshot.workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("merge");
    const covered = getWorkbookCellReadModel(snapshot, {row: 0, col: 1});
    expect(covered).toMatchObject({coord: {row: 0, col: 1}, anchor: {row: 0, col: 0}, bounds, cell: {input: "merge"}, isAnchor: false, isCovered: true, isMerged: true});
    expect(covered.bounds.bottomRight.row - covered.bounds.topLeft.row + 1).toBe(2);
    expect(covered.bounds.bottomRight.col - covered.bounds.topLeft.col + 1).toBe(2);
    const batch = getWorkbookCellReadModels(snapshot, {topLeft: {row: 0, col: 1}, bottomRight: {row: 0, col: 1}});
    expect(batch).toHaveLength(1); expect(batch[0]).toMatchObject({anchor: {row: 0, col: 0}, bounds, isAnchor: true, cell: {input: "merge"}});
  } finally {session.dispose();}
});
