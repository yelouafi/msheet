import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession} from "../workbook-session";
import type {WorkbookChartTypeCommand} from "../workbook-chart-type";
const sheetId = "sheet-1", objectId = "object-1";
async function fixture(bubble = false) {
  const session = createWorkbookSession({rows: 30, cols: 20}, () => {});
  await session.pasteText(bubble ? "1\t10\t100\n2\t\t200\n3\t30\t300" : "Month\tX\tY\tSize\nJan\t1\t10\t100\nFeb\t2\t20\t200");
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 3,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 500, height: 300},
    chart: {type: bubble ? "bubble" : "column", title: "Keep", source: {kind: "range", sheetId, orientation: "columns",
      range: {start: {row: 0, col: 0}, end: {row: 2, col: bubble ? 2 : 3}}},
      dataOptions: {includeHiddenRows: false, includeHiddenColumns: false}, style: {palette: ["#ff0000", "#00ff00", "#0000ff"]}}}});
  return session;
}
const command = (session: ReturnType<typeof createWorkbookSession>, chartType: WorkbookChartTypeCommand["chartType"]): WorkbookChartTypeCommand =>
  ({kind: "session.setChartType", sheetId, objectId, expectedRevision: session.snapshot().workbook.revision, chartType});
it("selects the visible identity for Pie, retains dormant series, and restores canonical Bubble role order", async () => {
  const session = await fixture();
  await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 1, hidden: true}]});
  const before = session.snapshot().workbook.document();
  expect((await session.execute(command(session, "pie"))).status).toBe("committed");
  expect(session.snapshot().workbook.chartSeriesDefinitions(objectId)?.series).toMatchObject([
    {sourceLine: {sheetId, range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}}, color: "#00ff00"}, {sourceLine: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}}, color: "#ff0000"}, {sourceLine: {sheetId, range: {start: {row: 1, col: 3}, end: {row: 2, col: 3}}}, color: "#0000ff"},
  ]);
  expect(session.snapshot().workbook.chartData(objectId)?.series[0].points.map(point => point.y.numericValue)).toEqual([10, 20]);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); await session.redo();
  await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 1, hidden: false}]});
  expect(session.snapshot().workbook.chartData(objectId)?.series[0].name).toBe("Y");
  expect((await session.execute(command(session, "bubble"))).status).toBe("committed");
  const data = session.snapshot().workbook.chartData(objectId)!;
  expect(data.series).toHaveLength(1); expect(data.series[0]).toMatchObject({name: "Y", color: "#00ff00"});
  expect(data.series[0].points.map(point => [point.x?.numericValue, point.y.numericValue, point.bubbleSize?.numericValue])).toEqual([[1, 10, 100], [2, 20, 200]]);
  await session.execute(command(session, "column"));
  expect(session.snapshot().workbook.chartData(objectId)!.series.map(series => series.name)).toEqual(["X", "Y", "Size"]); session.dispose();
});
it("retains headerless Bubble layout, blank/hidden samples and category indexes across Pie and back", async () => {
  const session = await fixture(true);
  await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 0, hidden: true}]});
  const before = session.snapshot().workbook.document(), original = session.snapshot().workbook.chartData(objectId, "unfiltered")!;
  expect((await session.execute(command(session, "pie"))).status).toBe("committed");
  const pie = session.snapshot().workbook.chartData(objectId, "unfiltered")!;
  // Pie categories also carry the line a new slice color would persist.
  expect(pie.categories.map(({sourceLine: _line, ...category}) => category)).toEqual(original.categories);
  expect(pie.categories.map(category => category.sourceLine)).toEqual([0, 1, 2].map(row => ({sheetId, range: {start: {row, col: 1}, end: {row, col: 1}}})));
  expect(pie.series[0].points.map(point => point.y)).toEqual(original.series[0].points.map(point => point.y));
  expect(session.snapshot().workbook.chartData(objectId)!.categories.map(category => category.index)).toEqual([1, 2]);
  const object = session.snapshot().workbook.object(objectId)!;
  expect(object.kind === "chart" && object.chart?.source).toMatchObject({layout: "bubble"});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); await session.redo();
  expect((await session.execute(command(session, "bubble"))).status).toBe("committed");
  expect(session.snapshot().workbook.chartData(objectId, "unfiltered")!.series[0].points).toEqual(original.series[0].points); session.dispose();
});
it("normalizes combo overrides while preserving explicit split references and auxiliary roles", async () => {
  const session = await fixture();
  const object = session.snapshot().workbook.object(objectId)!;
  if (object.kind !== "chart") throw new Error("Expected chart");
  const valuesSource = {sheetId, areas: [{start: {row: 1, col: 2}, end: {row: 1, col: 2}}, {start: {row: 2, col: 3}, end: {row: 2, col: 3}}]};
  await session.execute({kind: "chart.update", objectId, definition: {sheetId, name: object.name, zIndex: object.zIndex, anchor: {...object.anchor},
    chart: {type: "column", series: [{valuesSource, xValuesSource: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}},
      bubbleSizeSource: {sheetId, range: {start: {row: 1, col: 3}, end: {row: 2, col: 3}}}, chartType: "scatter", axisGroup: "secondary"}]}}});
  await session.execute(command(session, "pie"));
  let spec = session.snapshot().workbook.chartSeriesDefinitions(objectId)!.series[0];
  expect(spec.valuesSource).toEqual(valuesSource); expect(spec.xValuesSource).toBeTruthy(); expect(spec.bubbleSizeSource).toBeTruthy();
  expect(spec.chartType).toBeUndefined(); expect(spec.axisGroup).toBeUndefined();
  await session.execute(command(session, "bubble")); spec = session.snapshot().workbook.chartSeriesDefinitions(objectId)!.series[0];
  expect(spec.valuesSource).toEqual(valuesSource);
  expect(session.snapshot().workbook.chartData(objectId)!.series[0].points.map(point => point.y.numericValue)).toEqual([10, 200]); session.dispose();
});
it("rejects invalid, stale, editing and protected type changes atomically", async () => {
  const session = await fixture(), before = session.snapshot().workbook;
  expect((await session.execute(command(session, "unknown" as WorkbookChartTypeCommand["chartType"]))).status).toBe("rejected");
  expect(session.snapshot().workbook).toBe(before);
  const stale = command(session, "pie"); await session.execute(command(session, "line"));
  expect(await session.execute(stale)).toMatchObject({status: "rejected", code: "staleRevision"});
  const input = command(session, "pie"); session.beginEdit("draft");
  expect(await session.execute(input)).toMatchObject({status: "rejected", code: "editing"}); session.cancelEdit();
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editObjects: false}}});
  const protectedVersion = session.snapshot().workbook;
  expect((await session.execute(command(session, "pie"))).status).toBe("rejected"); expect(session.snapshot().workbook).toBe(protectedVersion); session.dispose();
});
it("keeps the selected Pivot Pie identity through measure reorder and never substitutes a missing series", async () => {
  const session = await fixture();
  const measures = [{id: "x", sourceFieldId: "x", caption: "X", summarizeBy: "sum" as const}, {id: "y", sourceFieldId: "y", caption: "Y", summarizeBy: "sum" as const}];
  const definition = {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures};
  await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 8},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 3}}, fieldIds: ["month", "x", "y", "size"], refreshPolicy: "manual"}, definition});
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Pivot", zIndex: 5,
    anchor: {cell: {row: 5, col: 0}, offsetX: 0, offsetY: 0, width: 500, height: 300},
    chart: {pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: "pivot-1", orientation: "columns"}}}});
  const key = session.snapshot().workbook.chartData("object-2")!.series[0].semanticKey;
  expect((await session.execute({...command(session, "pie"), objectId: "object-2"})).status).toBe("committed");
  await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...definition, measures: [...measures].reverse()}}]});
  expect(session.snapshot().workbook.chartData("object-2")!.series[0].semanticKey).toBe(key);
  expect(session.snapshot().workbook.chartData("object-2")!.series[0].name).toBe("X");
  await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...definition, measures: [measures[1]]}}]});
  expect(session.snapshot().workbook.chartData("object-2")!.series).toEqual([]);
  await session.execute({...command(session, "column"), objectId: "object-2"});
  expect(session.snapshot().workbook.chartData("object-2")!.series.map(series => series.name)).toEqual(["Y"]); session.dispose();
});
