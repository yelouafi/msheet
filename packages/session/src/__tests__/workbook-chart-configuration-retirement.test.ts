import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import type {ChartSeriesSpec} from "@msheet/workbook-runtime";
import {createWorkbookSession, createWorkbookChartEditor} from "../runtime";
const sheetId = "sheet-1", id = "object-1";
const range = (col: number, startRow = 1, endRow = 2, endCol = col) => ({sheetId, range: {start: {row: startRow, col}, end: {row: endRow, col: endCol}}});
const bubbleData = "Label\tX\tY\tSize\t3\t30\t300\nA\t1\t10\t100\t4\t40\t400\nB\t2\t20\t200";
async function fixture(data: string, endCol: number, bubble = false) {
  const session = createWorkbookSession({rows: 12, cols: 8}, error => {throw error;});
  try {
    await session.pasteText(data);
    expect(await session.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 0,
      anchor: {cell: {row: 0, col: 7}, offsetX: 12, offsetY: 12, width: 420, height: 260},
      chart: {type: "column", source: {kind: "range", ...range(0, 0, 2, endCol), orientation: "columns"}}}})).toMatchObject({status: "committed"});
    if (bubble) expect(await session.execute({kind: "session.setChartType", sheetId, objectId: id, expectedRevision: session.snapshot().workbook.revision, chartType: "bubble"})).toMatchObject({status: "committed"});
    const editor = createWorkbookChartEditor(session, id);
    return {session, editor,
      configure: (series: readonly ChartSeriesSpec[], categorySource: ReturnType<typeof range> | null = null) => session.execute({kind: "session.setChartDataConfiguration", objectId: id, sheetId, expectedRevision: session.snapshot().workbook.revision, series, categorySource}),
      data: () => session.snapshot().workbook.chartData(id),
      chart: () => session.snapshot().workbook.object(id)?.chart,
      dispose() {editor.dispose(); session.dispose();},
    };
  } catch (error) {session.dispose(); throw error;}
}
it("replaces original series and categories atomically with live labels and exact history", async () => {
  const f = await fixture("Month\tRevenue\tCost\t\tForecast\nJan\t10\t4\tNorth\t12\nFeb\t15\t6\tSouth\t18", 2);
  try {
    const before = f.session.snapshot().workbook.document();
    const series = [{color: "#EA4335", name: "Expenses", sourceIndex: 1}, {color: "#4285F4", sourceIndex: 0}, {color: "#7E57C2", nameSource: {cell: {row: 0, col: 4}, sheetId}, valuesSource: range(4)}];
    expect(await f.configure(series, range(3))).toMatchObject({status: "committed"});
    expect(f.chart()).toMatchObject({categorySource: range(3), series: series.map(s => ({...s, color: s.color.toLowerCase()}))});
    expect(f.data()?.categories.map(c => c.text)).toEqual(["North", "South"]);
    expect(f.data()?.series.map(s => ({name: s.name, color: s.color, values: s.points.map(p => p.y.numericValue)}))).toEqual([{name: "Expenses", color: "#ea4335", values: [4, 6]}, {name: "Revenue", color: "#4285f4", values: [10, 15]}, {name: "Forecast", color: "#7e57c2", values: [12, 18]}]);
    expect(f.editor.read()).toMatchObject({categoryRangeText: "D2:D3", series: [
      {color: "#ea4335", index: 0, name: "Expenses", sourceIndex: 1, valuesRangeText: "C2:C3"},
      {color: "#4285f4", index: 1, name: "Revenue", nameRangeText: "B1", sourceIndex: 0, valuesRangeText: "B2:B3"},
      {color: "#7e57c2", index: 2, name: "Forecast", nameRangeText: "E1", sourceIndex: null, valuesRangeText: "E2:E3", valuesSourceOverridden: true},
    ]});
    const configured = f.session.snapshot().workbook.document();
    await f.session.undo(); expect(f.session.snapshot().workbook.document()).toEqual(before);
    await f.session.redo(); expect(f.session.snapshot().workbook.document()).toEqual(configured);
    expect(await f.session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "Gross sales"}, {row: 0, col: 4, input: "Plan"}, {row: 2, col: 3, input: "West"}]})).toMatchObject({status: "committed"});
    expect(f.editor.read()?.series.map(s => s.name)).toEqual(["Expenses", "Gross sales", "Plan"]);
    expect(f.data()?.categories.map(c => c.text)).toEqual(["North", "West"]);
    const renamed = f.session.snapshot().workbook.document();
    expect(await f.configure([series[0]], range(0, 3, 4, 1))).toMatchObject({status: "rejected"});
    expect(f.session.snapshot().workbook.document()).toEqual(renamed);
    expect(await f.configure([series[0]])).toMatchObject({status: "committed"});
    expect(f.editor.read()).toMatchObject({categoryRangeText: "", seriesCount: 1, series: [{name: "Expenses", sourceIndex: 1}]});
    const reduced = f.session.snapshot().workbook.document();
    await f.session.undo(); expect(f.session.snapshot().workbook.document()).toEqual(renamed);
    await f.session.undo(); expect(f.session.snapshot().workbook.document()).toEqual(configured);
    await f.session.undo(); expect(f.session.snapshot().workbook.document()).toEqual(before);
    await f.session.redo(); await f.session.redo(); await f.session.redo(); expect(f.session.snapshot().workbook.document()).toEqual(reduced);
  } finally {f.dispose();}
});
it("accepts original unequal series/category lengths without truncating independent values", async () => {
  const f = await fixture("Month\tRevenue\t\t\t\nJan\t10\t\tNorth\t12\nFeb\t15\t\t\t18\n\t\t\t\t25", 1);
  try {
    const before = f.session.snapshot().workbook.document();
    expect(await f.configure([{sourceIndex: 0}, {valuesSource: range(4, 1, 3)}], range(3, 1, 1))).toMatchObject({status: "committed"});
    expect(f.data()?.categories.map(c => c.text)).toEqual(["North", "2"]);
    expect(f.data()?.series.map(s => s.points.map(p => p.y.numericValue))).toEqual([[10, 15], [12, 18, 25]]);
    const after = f.session.snapshot().workbook.document();
    await f.session.undo(); expect(f.session.snapshot().workbook.document()).toEqual(before);
    await f.session.redo(); expect(f.session.snapshot().workbook.document()).toEqual(after);
  } finally {f.dispose();}
});
it("bulk-configures the original dual-origin Bubble series with duplicate metadata indexes", async () => {
  const f = await fixture(bubbleData, 3, true);
  try {
    const before = f.session.snapshot().workbook.document();
    const series = [{sourceIndex: 1, valuesSource: range(2), xValuesSource: range(1), bubbleSizeSource: range(3)}, {sourceIndex: 1, valuesSource: range(5, 0, 1), xValuesSource: range(4, 0, 1), bubbleSizeSource: range(6, 0, 1)}];
    expect(await f.configure(series)).toMatchObject({status: "committed"}); expect(f.chart()?.series).toEqual(series);
    expect(f.data()?.series.map(s => ({sourceIndex: s.sourceIndex, values: s.points.map(p => p.y.numericValue), x: s.points.map(p => p.x?.numericValue)}))).toEqual([{sourceIndex: 1, values: [10, 20], x: [1, 2]}, {sourceIndex: 1, values: [30, 40], x: [3, 4]}]);
    const after = f.session.snapshot().workbook.document(); await f.session.undo(); expect(f.session.snapshot().workbook.document()).toEqual(before);
    await f.session.redo(); expect(f.session.snapshot().workbook.document()).toEqual(after);
  } finally {f.dispose();}
});
it("validates Bubble metadata indexes against the full original source", async () => {
  const f = await fixture("Label\tX\tY\tSize\nA\t1\t10\t100\nB\t2\t20\t200", 3, true);
  try {
    expect(f.session.snapshot().workbook.chartSeriesDefinitions(id)?.sourceSeries?.map(s => s.sourceIndex)).toEqual([0, 1, 2]);
    const before = f.session.snapshot().workbook.document(), roles = {valuesSource: range(2), xValuesSource: range(1), bubbleSizeSource: range(3)};
    const series = [{...roles, sourceIndex: 0}, {...roles, sourceIndex: 2}];
    expect(await f.configure(series)).toMatchObject({status: "committed"}); expect(f.chart()?.series).toEqual(series);
    const after = f.session.snapshot().workbook.document();
    expect(await f.configure([{...roles, sourceIndex: 3}])).toMatchObject({status: "rejected"}); expect(f.session.snapshot().workbook.document()).toEqual(after);
    await f.session.undo(); expect(f.session.snapshot().workbook.document()).toEqual(before);
    await f.session.redo(); expect(f.session.snapshot().workbook.document()).toEqual(after);
  } finally {f.dispose();}
});
it("rejects invalid bulk configurations and stale or editing submissions without partial changes", async () => {
  const f = await fixture("Month\tRevenue\tCost\nJan\t10\t4\nFeb\t15\t6", 2);
  try {
    const before = f.session.snapshot();
    for (const series of [[], [{sourceIndex: 0}, {sourceIndex: 0}], [{sourceIndex: 5}], [{sourceIndex: 0, valuesSource: range(1)}], [{valuesSource: range(1, 1, 2, 2)}], [{valuesSource: range(1), nameSource: {sheetId: "missing", cell: {row: 0, col: 0}}}]]) {
      expect(await f.configure(series)).toMatchObject({status: "rejected"});
      expect(f.session.snapshot()).toBe(before);
    }
    const stale = {kind: "session.setChartDataConfiguration" as const, objectId: id, sheetId, expectedRevision: before.workbook.revision, series: [{sourceIndex: 0}], categorySource: null};
    await f.session.execute({kind: "cells.write", sheetId, writes: [{row: 9, col: 0, input: "1"}]});
    const changed = f.session.snapshot();
    expect(await f.session.execute(stale)).toMatchObject({status: "rejected", code: "staleRevision"}); expect(f.session.snapshot()).toBe(changed);
    f.session.beginEdit("draft"); const editing = f.session.snapshot();
    expect(await f.configure([{sourceIndex: 0}])).toMatchObject({status: "rejected", code: "editing"}); expect(f.session.snapshot()).toBe(editing);
  } finally {f.dispose();}
});
