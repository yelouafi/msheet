import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
it.each(["up", "left"] as const)("restores the original collapsed %s merge through exact history", async shift => {
  const s = createWorkbookSession({rows: 8, cols: 8}, error => {throw error;}), sheetId = "sheet-1";
  try {
    const start = {row: 1, col: 1}, range = {start, end: shift === "up" ? {row: 2, col: 1} : {row: 1, col: 2}};
    expect(await s.execute({kind: "cells.merge", sheetId, range, mode: "all", coveredContent: "reject"})).toMatchObject({status: "committed"});
    await s.clearHistory(); s.selectCell(sheetId, start); const before = s.snapshot();
    expect(await s.execute({kind: "session.shiftSelectionCells", axis: shift === "up" ? "row" : "column", operation: "delete"})).toMatchObject({status: "committed"});
    const after = s.snapshot(); expect(after.workbook.sheet(sheetId).merges).toEqual({}); expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(Object.values(s.snapshot().workbook.sheet(sheetId).merges)).toEqual([range]);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(s.snapshot().workbook.sheet(sheetId).merges).toEqual({});
  } finally {s.dispose();}
});
it.each(["up", "left"] as const)("restores original table-chart detachment after deleting %s", async shift => {
  const s = createWorkbookSession({rows: 8, cols: 8}, error => {throw error;}), sheetId = "sheet-1";
  try {
    await s.createSheet("Sheet2"); const chartSheetId = s.snapshot().activeSheetId;
    const range = {start: {row: 1, col: 1}, end: {row: 2, col: 2}};
    expect(await s.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [["Category", "Value"], ["A", "10"]].flatMap((row, r) => row.map((input, c) => ({row: r + 1, col: c + 1, input})))},
      {kind: "table.create", sheetId, ...range, hasHeaders: true},
    ]})).toMatchObject({status: "committed"});
    const table = Object.values(s.snapshot().workbook.tables)[0];
    expect(await s.execute({kind: "chart.create", definition: {sheetId: chartSheetId, name: "Chart", zIndex: 0,
      anchor: {cell: {row: 0, col: 0}, offsetX: 12, offsetY: 12, width: 420, height: 260},
      chart: {type: "column", source: {kind: "table", tableId: table.id, columnIds: table.columns.map(column => column.id), orientation: "columns"}},
    }})).toMatchObject({status: "committed"});
    const chartId = s.snapshot().workbook.objects(chartSheetId)[0].id;
    await s.clearHistory(); s.select(sheetId, {activeCell: range.start, ranges: [range]}); const before = s.snapshot();
    expect(await s.execute({kind: "session.shiftSelectionCells", axis: shift === "up" ? "row" : "column", operation: "delete"})).toMatchObject({status: "committed"});
    const after = s.snapshot(); expect(after.workbook.tables[table.id]).toBeUndefined();
    expect(after.workbook.object(chartId)?.chart?.source).toBeUndefined(); expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(s.snapshot().workbook.object(chartId)?.chart?.source).toMatchObject({kind: "table", tableId: table.id});
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(s.snapshot().workbook.object(chartId)?.chart?.source).toBeUndefined();
  } finally {s.dispose();}
});
