import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookChartPanelReadModel} from "../workbook-chart-panel-read-model";
import {getWorkbookChartSourceCatalogReadModel} from "../workbook-chart-source-catalog";
import {getWorkbookChartSeriesReadModel} from "../workbook-chart-series-read-model";
const sheetId = "sheet-1", objectId = "object-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});

it("keeps a selected explicit global source in the editor when a local name shadows it", async () => {
  const session = await fixture();
  await session.execute({kind: "name.setRange", name: "Sales", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  await session.execute({kind: "name.setRange", name: "Data", sheetId: "sheet-2", scope: {kind: "worksheet", sheetId}, start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  const choice = getWorkbookChartSourceCatalogReadModel(session.snapshot(), objectId)!.namedRanges.find(name => name.name === "Sales")!;
  expect((await session.execute(choice.selectCommand!)).status).toBe("committed");
  expect((await session.execute({kind: "name.rename", name: "Sales", newName: "Data"})).status).toBe("committed");
  const model = getWorkbookChartSourceCatalogReadModel(session.snapshot(), objectId)!;
  expect(model.namedRanges).toHaveLength(1);
  expect(model.namedRanges[0]).toMatchObject({name: "Data", scope: {kind: "workbook"}, areas: [{sheetId, range: range(0, 0, 2, 1)}],
    selectCommand: {source: {scope: {kind: "workbook"}}}});
  await session.execute(model.namedRanges[0].selectCommand!);
  expect(session.snapshot().workbook.chartData(objectId)!.series[0].points.map(point => point.y.numericValue)).toEqual([10, 20]);
  session.dispose();
});
async function fixture() {
  const session = createWorkbookSession({rows: 30, cols: 20}, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  await session.execute({kind: "sheet.create", name: "Other"});
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {}}});
  return session;
}
it("resolves names in the chart owner's scope and exposes executable table choices", async () => {
  const session = await fixture();
  await session.execute({kind: "name.setRange", name: "Data", sheetId: "sheet-2", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  await session.execute({kind: "name.setRange", name: "Data", sheetId, scope: {kind: "worksheet", sheetId}, start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  await session.execute({kind: "name.setRange", name: "OtherOnly", sheetId: "sheet-2", scope: {kind: "worksheet", sheetId: "sheet-2"}, start: {row: 0, col: 0}});
  await session.execute({kind: "name.setFormula", name: "Computed", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=1+2"});
  await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  session.activateSheet("sheet-2");
  const snapshot = session.snapshot(), model = getWorkbookChartSourceCatalogReadModel(snapshot, objectId)!;
  expect(model.errors).toEqual([]); expect(model.namedRanges).toHaveLength(1);
  expect(model.namedRanges[0]).toMatchObject({name: "Data", scope: {kind: "worksheet", sheetId}, areas: [{sheetId, range: range(0, 0, 2, 1)}]});
  expect(model.tables[0].columns.map(column => column.name)).toEqual(["Month", "Sales"]);
  expect(getWorkbookChartSourceCatalogReadModel(snapshot, objectId)).toBe(model); expect(session.snapshot()).toBe(snapshot);
  expect((await session.execute(model.tables[0].selectCommand!)).status).toBe("committed");
  expect(session.snapshot().workbook.object(objectId)).toMatchObject({chart: {source: {kind: "table", tableId: model.tables[0].id}}});
  expect(await session.execute(model.namedRanges[0].selectCommand!)).toMatchObject({status: "rejected", code: "staleRevision"});
  session.beginEdit("draft");
  expect(getWorkbookChartSourceCatalogReadModel(session.snapshot(), objectId)!.tables[0].selectCommand).toBeNull();
  session.cancelEdit(); session.dispose();
});
it("keeps cross-sheet static name areas exact without inventing a one-sheet series range", async () => {
  const session = await fixture();
  await session.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "Mar"}, {row: 0, col: 1, input: "30"}]});
  const name = session.snapshot().workbook.sheets[0].name;
  expect((await session.execute({kind: "name.setFormula", name: "SplitData", sheetId, baseCell: {row: 0, col: 0},
    refersTo: `=('${name}'!$A$1:$B$3,'Other'!$A$1:$B$1)`})).status).toBe("committed");
  const snapshot = session.snapshot(), model = getWorkbookChartSourceCatalogReadModel(snapshot, objectId)!;
  expect(model.namedRanges[0].areas).toEqual([{sheetId, range: range(0, 0, 2, 1)}, {sheetId: "sheet-2", range: range(0, 0, 0, 1)}]);
  expect((await session.execute(model.namedRanges[0].selectCommand!)).status).toBe("committed");
  const series = getWorkbookChartSeriesReadModel(session.snapshot(), objectId)!;
  expect(series.readError).toBeNull(); expect(series.items[0]).toMatchObject({name: "Sales", valuesSource: null});
  expect(session.snapshot().workbook.chartData(objectId)!.series[0].points.map(point => point.y.numericValue)).toEqual([10, 20, 30]);
  expect(Object.isFrozen(model.namedRanges[0].areas)).toBe(true); session.dispose();
});
it("offers retained Pivot results at their current placement and keeps old catalogs owned", async () => {
  const session = await fixture();
  await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 5, col: 8},
    source: {kind: "range", sheetId, range: range(0, 0, 2, 1), fieldIds: ["month", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
  const snapshot = session.snapshot(), before = snapshot.workbook.document(), model = getWorkbookChartSourceCatalogReadModel(snapshot, objectId)!;
  expect(model.pivotTables).toHaveLength(1); expect(model.pivotTables[0]).toMatchObject({id: "pivot-1", name: "Report", sheetId, range: {start: {row: 5, col: 8}}});
  expect(snapshot.workbook.document()).toEqual(before);
  expect((await session.execute(model.pivotTables[0].selectCommand!)).status).toBe("committed");
  await session.execute({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId: "sheet-2", anchor: {row: 10, col: 3}}]});
  expect(getWorkbookChartSourceCatalogReadModel(session.snapshot(), objectId)!.pivotTables[0]).toMatchObject({sheetId: "sheet-2", sheetName: "Other", range: {start: {row: 10, col: 3}}});
  expect(model.pivotTables[0].range.start).toEqual({row: 5, col: 8});
  expect(session.snapshot().workbook.chartData(objectId)!.series[0].points.map(point => point.y.numericValue)).toContain(30);
  session.dispose();
});

it("marks whole named chart sources unavailable without changing the chart", async () => {
  const session = await fixture();
  try {
    expect(await session.execute({kind: "name.setFormula", name: "Data", sheetId, baseCell: {row: 0, col: 0},
      refersTo: "='Sheet1'!$C:$C"})).toMatchObject({status: "committed"});
    const before = session.snapshot();
    const model = getWorkbookChartSourceCatalogReadModel(before, objectId)!;
    expect(model.namedRanges).toHaveLength(1);
    expect(model.namedRanges[0]).toMatchObject({name: "Data", selectCommand: null, unavailableReason: "wholeAxisUnsupported"});
    expect(model.errors).toEqual([]);
    const panel = getWorkbookChartPanelReadModel(before, objectId)!;
    expect(panel.namedRangeSourceOptions).toHaveLength(1);
    expect(panel.namedRangeSourceOptions[0]).toMatchObject({name: "Data", unavailableReason: "wholeAxisUnsupported"});
    expect(await session.execute({kind: "session.setChartSource", objectId, sheetId, expectedRevision: before.workbook.revision,
      source: {kind: "namedRange", name: "Data", orientation: "columns"}})).toMatchObject({status: "rejected", code: "wholeAxisUnsupported"});
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().workbook.object(objectId)?.chart?.source).toBeUndefined();
  } finally {session.dispose();}
});
