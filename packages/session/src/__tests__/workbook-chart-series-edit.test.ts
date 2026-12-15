import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession} from "../workbook-session";
const sheetId = "sheet-1", objectId = "object-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const target = (session: ReturnType<typeof createWorkbookSession>) => ({sheetId, objectId, expectedRevision: session.snapshot().workbook.revision});
async function fixture(bubble = false) {
  const session = createWorkbookSession({rows: 30, cols: 20}, () => {});
  await session.pasteText(bubble ? "1\t10\t100\n2\t\t200\n3\t30\t300" : "Month\tSales\tCosts\tExtra\nJan\t10\t5\t30\nFeb\t20\t8\t40");
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 3,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 500, height: 300},
    chart: {type: bubble ? "bubble" : "column", title: "Keep", source: {kind: "range", sheetId, orientation: "columns", range: range(0, 0, 2, 2)},
      dataOptions: {includeHiddenRows: false, includeHiddenColumns: false}, style: {palette: ["#ff0000", "#00ff00", "#0000ff"]},
      seriesStyles: [{line: {width: 3}}, {marker: {shape: "diamond"}}]}}});
  return session;
}
it("makes Bubble roles explicit without losing blank/hidden samples or reclassifying categories", async () => {
  const session = await fixture(true);
  await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 0, hidden: true}]});
  const snapshot = session.snapshot().workbook, before = snapshot.document(), data = snapshot.chartData(objectId, "unfiltered")!;
  const source = {sheetId, range: range(0, 0, 2, 0)};
  const pending = session.execute({kind: "session.setChartSeriesRange", ...target(session), seriesIndex: 1, role: "xValues", source});
  source.range.end.row = 1;
  expect((await pending).status).toBe("committed");
  const after = session.snapshot().workbook.chartData(objectId, "unfiltered")!;
  expect(after.categories).toEqual(data.categories);
  expect(after.series[0].points).toEqual(data.series[0].points);
  expect(after.series[0].points).toHaveLength(3); expect(after.series[0].points[1].y.numericValue).toBeNull();
  expect(session.snapshot().workbook.chartData(objectId)!.series[0].points.map(point => point.index)).toEqual([1, 2]);
  expect(session.snapshot().workbook.chartSeriesDefinitions(objectId)?.series).toMatchObject([{
    valuesSource: {sheetId, range: range(0, 1, 2, 1)}, xValuesSource: {sheetId, range: range(0, 0, 2, 0)}, bubbleSizeSource: {sheetId, range: range(0, 2, 2, 2)}, color: "#00ff00",
  }]);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});
it("reorders, adds and removes retained series while keeping their colors, styles and data identity", async () => {
  const session = await fixture();
  await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 2, hidden: true}]});
  const before = session.snapshot().workbook.document();
  expect((await session.execute({kind: "session.moveChartSeries", ...target(session), seriesIndex: 1, toIndex: 0})).status).toBe("committed");
  expect(session.snapshot().workbook.chartSeriesDefinitions(objectId)?.series).toMatchObject([
    {sourceLine: {sheetId, range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}}, color: "#00ff00", style: {marker: {shape: "diamond"}}}, {sourceLine: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}}, color: "#ff0000", style: {line: {width: 3}}},
  ]);
  expect(session.snapshot().workbook.chartData(objectId, "unfiltered")!.series.map(series => series.points.map(point => point.y.numericValue))).toEqual([[5, 8], [10, 20]]);
  expect((await session.execute({kind: "session.addChartSeries", ...target(session), source: {sheetId, range: range(1, 3, 2, 3)}, name: " Extra "})).status).toBe("committed");
  expect(session.snapshot().workbook.chartData(objectId, "unfiltered")!.series[2]).toMatchObject({name: "Extra"});
  expect((await session.execute({kind: "session.removeChartSeries", ...target(session), seriesIndex: 1})).status).toBe("committed");
  expect(session.snapshot().workbook.chartData(objectId, "unfiltered")!.series.map(series => series.points.map(point => point.y.numericValue))).toEqual([[5, 8], [30, 40]]);
  await session.undo(); await session.undo(); await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});
it("sets split value references and live name cells, then restores automatic names", async () => {
  const session = await fixture();
  expect((await session.execute({kind: "session.setChartSeriesRange", ...target(session), seriesIndex: 0, role: "values",
    source: {sheetId, areas: [range(1, 1), range(2, 3)]}})).status).toBe("committed");
  const spec = session.snapshot().workbook.chartSeriesDefinitions(objectId)!.series[0];
  expect(spec.sourceIndex).toBeUndefined(); expect(spec.valuesSource).toEqual({sheetId, areas: [range(1, 1), range(2, 3)]});
  expect(session.snapshot().workbook.chartData(objectId)!.series[0].points.map(point => point.y.numericValue)).toEqual([10, 40]);
  await session.execute({kind: "session.setChartSeriesName", ...target(session), seriesIndex: 1, input: {kind: "cell", source: {sheetId, cell: {row: 0, col: 3}}}});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "Forecast"}]});
  expect(session.snapshot().workbook.chartData(objectId)!.series[1].name).toBe("Forecast");
  await session.execute({kind: "session.setChartSeriesName", ...target(session), seriesIndex: 1, input: {kind: "text", text: " Manual "}});
  expect(session.snapshot().workbook.chartData(objectId)!.series[1].name).toBe("Manual");
  await session.execute({kind: "session.setChartSeriesName", ...target(session), seriesIndex: 1, input: {kind: "automatic"}});
  expect(session.snapshot().workbook.chartData(objectId)!.series[1].name).toBe("Costs"); session.dispose();
});
it("rejects invalid, stale, editing and protected edits without altering the workbook", async () => {
  const session = await fixture(true);
  for (const command of [
    {kind: "session.removeChartSeries" as const, ...target(session), seriesIndex: 1},
    {kind: "session.setChartSeriesRange" as const, ...target(session), seriesIndex: 1, role: "values" as const, source: {sheetId, range: range(0, 0, 2, 2)}},
    {kind: "session.addChartSeries" as const, ...target(session), source: {sheetId, range: range(0, 0, 2, 2)}},
    {kind: "session.setChartSeriesName" as const, ...target(session), seriesIndex: 1, input: {kind: "cell" as const, source: {sheetId: "missing", cell: {row: 0, col: 0}}}},
  ]) {
    const before = session.snapshot().workbook;
    expect((await session.execute(command)).status).toBe("rejected"); expect(session.snapshot().workbook).toBe(before);
  }
  const stale = {kind: "session.setChartSeriesName" as const, ...target(session), seriesIndex: 1, input: {kind: "text" as const, text: "Stale"}};
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 10, col: 0, input: "1"}]});
  expect(await session.execute(stale)).toMatchObject({status: "rejected", code: "staleRevision"});
  const edit = {...stale, ...target(session)}; const pending = session.execute(edit); session.beginEdit("draft");
  expect(await pending).toMatchObject({status: "rejected", code: "editing"}); session.cancelEdit();
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editObjects: false}}});
  const before = session.snapshot().workbook;
  expect((await session.execute({...stale, ...target(session)})).status).toBe("rejected"); expect(session.snapshot().workbook).toBe(before); session.dispose();
});
it("adds to an implicit Bubble chart and then reorders/removes without losing the original role data", async () => {
  const session = await fixture(true), before = session.snapshot().workbook.document();
  const points = session.snapshot().workbook.chartData(objectId, "unfiltered")!.series[0].points;
  expect((await session.execute({kind: "session.addChartSeries", ...target(session), source: {sheetId, range: range(0, 1, 2, 1)}, name: "Extra", color: "#0000ff"})).status).toBe("committed");
  expect(session.snapshot().workbook.chartData(objectId, "unfiltered")!.series).toHaveLength(2);
  expect(session.snapshot().workbook.chartData(objectId, "unfiltered")!.series[0].points).toEqual(points);
  expect((await session.execute({kind: "session.moveChartSeries", ...target(session), seriesIndex: 0, toIndex: 1})).status).toBe("committed");
  expect(session.snapshot().workbook.chartData(objectId, "unfiltered")!.series[1]).toMatchObject({points, color: "#00ff00"});
  expect((await session.execute({kind: "session.removeChartSeries", ...target(session), seriesIndex: 0})).status).toBe("committed");
  expect(session.snapshot().workbook.chartData(objectId, "unfiltered")!.series[0].points).toEqual(points);
  await session.undo(); await session.undo(); await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});
