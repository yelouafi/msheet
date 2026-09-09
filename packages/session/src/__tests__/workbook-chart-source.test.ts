import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookChartSourceReadModel, type WorkbookChartSourceCommand} from "../workbook-chart-source";
const sheetId = "sheet-1", objectId = "object-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
async function fixture() {
  const session = createWorkbookSession({rows: 30, cols: 20}, () => {});
  await session.pasteText("Month\tSales\tCosts\nJan\t10\t5\nFeb\t20\t8\nMar\t30\t9");
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Source chart", zIndex: 7,
    anchor: {cell: {row: 2, col: 4}, offsetX: 5, offsetY: 8, width: 500, height: 300},
    chart: {type: "line", title: "Keep", legend: {position: "bottom"}, source: {kind: "range", sheetId, range: range(0, 0, 3, 1), orientation: "columns"},
      categorySource: {sheetId, range: range(1, 0, 3)}, series: [{name: "Override", valuesSource: {sheetId, range: range(1, 1, 3)}}], seriesStyles: [{color: "#abcdef"}]}}});
  return session;
}
function target(session: ReturnType<typeof createWorkbookSession>) {
  return {sheetId, objectId, expectedRevision: session.snapshot().workbook.revision};
}
it("replaces exact source membership, owns caller data, resets mappings and preserves presentation/history", async () => {
  const session = await fixture(), before = session.snapshot().workbook.document();
  const source = {kind: "range" as const, sheetId, areas: [range(0, 0, 1, 2), range(3, 0, 3, 2)], orientation: "columns" as const};
  const pending = session.execute({kind: "session.setChartSource", ...target(session), source});
  source.areas[1].start.row = 2;
  expect((await pending).status).toBe("committed");
  const read = getWorkbookChartSourceReadModel(session.snapshot(), objectId)!;
  expect(read.source).toEqual({...source, areas: [range(0, 0, 1, 2), range(3, 0, 3, 2)]});
  expect(read.categorySource).toBeNull();
  const object = session.snapshot().workbook.object(objectId)!;
  expect(object).toMatchObject({name: "Source chart", zIndex: 7, anchor: before.sheetObjects[objectId].anchor,
    chart: {title: "Keep", type: "line", legend: {position: "bottom"}}});
  if (object.kind !== "chart") throw new Error("Expected chart");
  expect(object.chart?.series).toBeUndefined(); expect(object.chart?.seriesStyles).toBeUndefined();
  expect(session.snapshot().workbook.chartData(objectId)?.series[0].points.map(point => point.y.numericValue)).toEqual([10, 30]);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  expect(read.source).toMatchObject({areas: [range(0, 0, 1, 2), range(3, 0, 3, 2)]});
  session.dispose();
});
it("normalizes a picked range, changes orientation, and edits category membership without changing series", async () => {
  const session = await fixture(), initial = session.snapshot().workbook.object(objectId)!;
  await session.execute({kind: "session.setChartCategorySource", ...target(session), source: {sheetId, areas: [range(1, 0), range(3, 0)]}});
  const category = session.snapshot().workbook.object(objectId)!;
  expect(category.kind === "chart" && category.chart?.series).toEqual(initial.kind === "chart" && initial.chart?.series);
  expect(getWorkbookChartSourceReadModel(session.snapshot(), objectId)?.categorySource).toMatchObject({areas: [range(1, 0), range(3, 0)]});
  await session.execute({kind: "session.setChartSourceRange", ...target(session), range: {start: {row: 3, col: 2}, end: {row: 0, col: 0}}});
  expect(getWorkbookChartSourceReadModel(session.snapshot(), objectId)?.source).toEqual({kind: "range", sheetId, orientation: "columns", range: range(0, 0, 3, 2)});
  await session.execute({kind: "session.setChartSourceOrientation", ...target(session), orientation: "rows"});
  expect(getWorkbookChartSourceReadModel(session.snapshot(), objectId)?.source).toMatchObject({orientation: "rows"});
  expect(session.snapshot().workbook.chartData(objectId)?.series).toHaveLength(3);
  await session.execute({kind: "session.setChartSource", ...target(session), source: null});
  expect(getWorkbookChartSourceReadModel(session.snapshot(), objectId)?.source).toBeNull();
  expect((await session.execute({kind: "session.setChartSourceOrientation", ...target(session), orientation: "columns"})).status).toBe("rejected");
  session.dispose();
});
it("rejects invalid, stale, editing and protected changes atomically", async () => {
  const session = await fixture();
  const invalid = [
    {kind: "session.setChartSource", source: {kind: "range", sheetId, range: range(0, 0, 40, 1), orientation: "columns"}},
    {kind: "session.setChartSource", source: false},
    {kind: "session.setChartCategorySource", source: {sheetId, range: range(0, 0, 2, 2)}},
    {kind: "session.setChartSourceRange", range: null},
    {kind: "session.setChartSourceRange", range: range(0, 0, 1, 1), sourceSheetId: "missing"},
  ];
  for (const input of invalid) {
    const before = session.snapshot().workbook;
    expect((await session.execute({...target(session), ...input} as WorkbookChartSourceCommand)).status).toBe("rejected");
    expect(session.snapshot().workbook).toBe(before);
  }
  const stale = {kind: "session.setChartSource" as const, ...target(session), source: null};
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 5, input: "99"}]});
  expect(await session.execute(stale)).toMatchObject({status: "rejected", code: "staleRevision"});
  const edit = {...stale, ...target(session)}; const pending = session.execute(edit); session.beginEdit("draft");
  expect(await pending).toMatchObject({status: "rejected", code: "editing"});
  expect(getWorkbookChartSourceReadModel(session.snapshot(), objectId)?.enabled).toBe(false); session.cancelEdit();
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editObjects: false}}});
  const protectedVersion = session.snapshot().workbook;
  expect(getWorkbookChartSourceReadModel(session.snapshot(), objectId)?.enabled).toBe(false);
  expect((await session.execute({...stale, ...target(session)})).status).toBe("rejected");
  expect(session.snapshot().workbook).toBe(protectedVersion); session.dispose();
});
it("retains table, named and pivot identities and keeps PivotChart source editing unavailable", async () => {
  const session = await fixture();
  await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 3, col: 2}});
  const table = Object.values(session.snapshot().workbook.tables)[0];
  const columnIds = [table.columns[0].id, table.columns[2].id];
  expect((await session.execute({kind: "session.setChartSource", ...target(session), source: {kind: "table", tableId: table.id, columnIds, orientation: "columns"}})).status).toBe("committed");
  expect(session.snapshot().workbook.chartData(objectId)?.series[0].points.map(point => point.y.numericValue)).toEqual([5, 8, 9]);
  await session.execute({kind: "name.setRange", name: "SalesData", sheetId, start: {row: 0, col: 0}, end: {row: 3, col: 1}});
  expect((await session.execute({kind: "session.setChartSource", ...target(session), source: {kind: "namedRange", name: "SalesData", orientation: "columns"}})).status).toBe("committed");
  expect(session.snapshot().workbook.chartData(objectId)?.series[0].points.map(point => point.y.numericValue)).toEqual([10, 20, 30]);
  await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 7},
    source: {kind: "range", sheetId, range: range(0, 1, 3, 1), fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}});
  const source = {kind: "pivotTableResult" as const, pivotTableId: "pivot-1", orientation: "columns" as const};
  expect((await session.execute({kind: "session.setChartSource", ...target(session), source})).status).toBe("committed");
  const before = session.snapshot().workbook.chartData(objectId);
  expect(before?.series[0].points.some(point => point.y.numericValue === 60)).toBe(true);
  await session.execute({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId, anchor: {row: 10, col: 7}}]});
  expect(session.snapshot().workbook.chartData(objectId)?.series[0].points.map(point => point.y.numericValue))
    .toEqual(before?.series[0].points.map(point => point.y.numericValue));
  expect((await session.execute({kind: "chart.create", definition: {sheetId, name: "Pivot chart", zIndex: 8,
    anchor: {cell: {row: 2, col: 4}, offsetX: 0, offsetY: 0, width: 500, height: 300}, chart: {pivotChart: true, source}}})).status).toBe("committed");
  expect(getWorkbookChartSourceReadModel(session.snapshot(), "object-2")?.enabled).toBe(false);
  const version = session.snapshot().workbook;
  expect((await session.execute({kind: "session.setChartSource", ...target(session), objectId: "object-2", source: null})).status).toBe("rejected");
  expect(session.snapshot().workbook).toBe(version); session.dispose();
});
