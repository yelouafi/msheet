import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookChartInsertionReadModel, type WorkbookInsertChartCommand} from "../workbook-chart-insertion";
const anchor = {cell: {row: 0, col: 3}, offsetX: 16, offsetY: 12, width: 520, height: 340};
function command(session: ReturnType<typeof createWorkbookSession>): WorkbookInsertChartCommand {
  const model = getWorkbookChartInsertionReadModel(session.snapshot());
  if (!model.enabled) throw new Error("Expected enabled insertion");
  return {kind: "session.insertChart", expectedRevision: model.expectedRevision, definition: {...model.definition, anchor}};
}
it("expands a single cell to its current region, inserts atomically and keeps captured navigation ownership", async () => {
  const session = createWorkbookSession({rows: 30, cols: 20}, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  session.select("sheet-1", {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}]});
  const input = command(session), before = session.snapshot().workbook.document();
  expect(input.definition.chart?.source).toMatchObject({kind: "range", orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}});
  expect((await session.execute(input)).status).toBe("committed");
  expect(session.snapshot().selectedSheetObjectId).toBe("object-1"); expect(session.snapshot().workbook.chartData("object-1")?.series[0].points).toHaveLength(2);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  const pending = session.execute(command(session));
  session.select("sheet-1", {activeCell: {row: 4, col: 0}, ranges: [{start: {row: 4, col: 0}, end: {row: 4, col: 0}}]});
  expect((await pending).status).toBe("committed"); expect(session.snapshot().selectedSheetObjectId).toBeNull();
  expect(session.snapshot().selection.activeCell).toEqual({row: 4, col: 0}); session.dispose();
});
it("rejects stale or editing submissions and creates uniquely named sourceless charts for blank cells", async () => {
  const session = createWorkbookSession({rows: 30, cols: 20}, () => {}), initial = command(session);
  expect(initial.definition.chart?.source).toBeUndefined();
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "1"}]});
  expect(await session.execute(initial)).toMatchObject({status: "rejected", code: "staleRevision"});
  expect(session.snapshot().workbook.objects("sheet-1")).toHaveLength(0);
  const next = command(session); session.beginEdit("draft");
  expect(await session.execute(next)).toMatchObject({status: "rejected", code: "unavailable"});
  expect(getWorkbookChartInsertionReadModel(session.snapshot()).enabled).toBe(false); session.cancelEdit();
  await session.execute(command(session)); expect(command(session).definition.name).toBe("Chart 2");
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}, {start: {row: 4, col: 0}, end: {row: 4, col: 0}}]});
  expect(getWorkbookChartInsertionReadModel(session.snapshot()).enabled).toBe(false); session.dispose();
});
it("binds a selected pivot result semantically so chart data follows report movement", async () => {
  const session = createWorkbookSession({rows: 30, cols: 20}, () => {}), sheetId = "sheet-1";
  await session.pasteText("Amount\n5");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  await session.execute({kind: "name.setPivotResult", name: "ReportData", pivotId: "pivot-1"});
  const named = Object.values(session.snapshot().workbook.namedRanges)[0];
  session.select(sheetId, {activeCell: named.start, ranges: [{start: named.start, end: named.end}]});
  const input = command(session); expect(input.definition.chart?.source).toMatchObject({kind: "pivotTableResult", pivotTableId: "pivot-1"});
  await session.execute(input);
  const before = session.snapshot().workbook.chartData("object-1");
  expect(before?.series[0].points.some(point => point.y.numericValue === 5)).toBe(true);
  await session.execute({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId, anchor: {row: 8, col: 4}}]});
  expect(session.snapshot().workbook.chartData("object-1")?.series[0].points.map(point => point.y.numericValue))
    .toEqual(before?.series[0].points.map(point => point.y.numericValue));
  session.dispose();
});
