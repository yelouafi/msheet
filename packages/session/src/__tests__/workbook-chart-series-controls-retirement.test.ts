import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import type {ChartDefinition} from "@msheet/workbook-runtime";
import {createWorkbookSession, createWorkbookChartEditor} from "../runtime";
const sheetId = "sheet-1", objectId = "object-1";
const range = (col: number) => ({sheetId, range: {start: {row: 1, col}, end: {row: 2, col}}});
async function fixture(chart?: ChartDefinition["chart"], data = "Month\tRevenue\tCost\tPlan\nJan\t10\t4\t12\nFeb\t15\t6\t18") {
  const session = createWorkbookSession({rows: 12, cols: 10}, error => {throw error;});
  try {
    await session.pasteText(data);
    expect(await session.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 0,
      anchor: {cell: {row: 0, col: 7}, offsetX: 12, offsetY: 12, width: 420, height: 260},
      chart: chart ?? {type: "column", source: {kind: "range", sheetId, orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}}}}}))
      .toMatchObject({status: "committed"});
    const editor = createWorkbookChartEditor(session, objectId);
    return {session, editor, edit: async (command: () => Promise<boolean>) => {editor.read(); expect(await command()).toBe(true);}};
  } catch (error) {session.dispose(); throw error;}
}
it("preserves the original centralized combination capabilities and exact history", async () => {
  const {session: s, editor, edit} = await fixture();
  try {
    expect(editor.read()?.series[0]).toMatchObject({allowedAxisGroups: ["primary", "secondary"], compatibleChartTypes: ["column", "line", "area", "scatter"]});
    const before = s.snapshot().workbook.document();
    await edit(() => editor.commands.setSeriesType(objectId, 0, "scatter"));
    expect(editor.read()?.series[0]).toMatchObject({allowedAxisGroups: ["secondary"], axisGroup: "secondary", chartTypeOverride: "scatter"});
    const scatter = s.snapshot().workbook.document();
    await edit(() => editor.commands.setType(objectId, "bar"));
    expect(editor.read()?.series[0]).toMatchObject({allowedAxisGroups: ["primary", "secondary"], chartTypeOverride: null});
    const bar = s.snapshot().workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(scatter);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo(); await s.redo(); expect(s.snapshot().workbook.document()).toEqual(bar);
  } finally {editor.dispose(); s.dispose();}
});
it("preserves original granular add, category, name, reorder and remove commands", async () => {
  const {session: s, editor, edit} = await fixture();
  try {
    const before = s.snapshot().workbook.document();
    await edit(() => editor.commands.addSeries(objectId, range(3), {name: "Forecast"}));
    await edit(() => editor.commands.setCategorySource(objectId, range(0)));
    await edit(() => editor.commands.setSeriesName(objectId, 2, {kind: "cell", source: {cell: {row: 0, col: 3}, sheetId}}));
    await edit(() => editor.commands.moveSeries(objectId, 2, 1));
    expect(editor.read()).toMatchObject({categoryRangeText: "A2:A3", seriesCount: 3, series: [
      {name: "Revenue", valuesRangeText: "B2:B3"}, {name: "Plan", nameRangeText: "D1", valuesRangeText: "D2:D3"}, {name: "Cost", valuesRangeText: "C2:C3"},
    ]});
    expect(s.snapshot().workbook.chartData(objectId)?.series.map(series => series.points.map(point => point.y.numericValue)))
      .toEqual([[10, 15], [12, 18], [4, 6]]);
    const reordered = s.snapshot().workbook.document();
    await edit(() => editor.commands.removeSeries(objectId, 2));
    expect(s.snapshot().workbook.object(objectId)?.chart?.series).toHaveLength(2);
    expect(editor.read()?.series).toHaveLength(2);
    const removed = s.snapshot().workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(reordered);
    for (let i=0;i<4;i++) await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
    for (let i=0;i<5;i++) await s.redo(); expect(s.snapshot().workbook.document()).toEqual(removed);
  } finally {editor.dispose(); s.dispose();}
});
it("edits the original visible Area and Scatter identities while preserving the hidden First presentation", async () => {
  const firstStyle = {line: {color: "#111111", width: 2}}, areaStyle = {fill: {color: "#222222"}}, scatterStyle = {marker: {shape: "diamond" as const, size: 8}};
  const {session: s, editor, edit} = await fixture({type: "line", dataOptions: {includeHiddenColumns: false},
    source: {kind: "range", sheetId, orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 2, col: 3}}},
    series: [{name: "First", sourceIndex: 0, style: firstStyle}, {axisGroup: "secondary", chartType: "area", name: "Area", sourceIndex: 1, style: areaStyle},
      {axisGroup: "secondary", chartType: "scatter", name: "Scatter", sourceIndex: 2, style: scatterStyle, xValuesSource: range(4)}]},
    "Label\tFirst\tArea\tScatter\tX\tNew X\nA\t10\t100\t1000\t1\t11\nB\t20\t200\t2000\t2\t12");
  try {
    expect(await s.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 1, hidden: true}]})).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.chartData(objectId)?.series).toMatchObject([{name: "Area", presentationIndex: 1, sourceIndex: 1}, {name: "Scatter", presentationIndex: 2, sourceIndex: 2}]);
    // Current editor retains the hidden row; visible targets are positions 1 and 2.
    expect(editor.read()?.series).toMatchObject([{name: "First", style: firstStyle},
      {axisGroup: "secondary", chartTypeOverride: "area", name: "Area", style: areaStyle, valuesRangeText: "C2:C3"},
      {axisGroup: "secondary", chartTypeOverride: "scatter", name: "Scatter", style: scatterStyle, valuesRangeText: "D2:D3", xValuesRangeText: "E2:E3"}]);
    expect(editor.read()?.series[0].color).toBe(firstStyle.line.color);
    const before = s.snapshot().workbook.document(), first = s.snapshot().workbook.object(objectId)?.chart?.series?.[0];
    await edit(() => editor.commands.setSeriesAxisGroup(objectId, 1, "primary"));
    await edit(() => editor.commands.setSeriesType(objectId, 1, "line"));
    await edit(() => editor.commands.setSeriesName(objectId, 1, {kind: "text", text: "Updated area"}));
    await edit(() => editor.commands.setSeriesRange(objectId, 2, "xValues", range(5)));
    const beforeStyle = s.snapshot().workbook.document(), updatedScatterStyle = {marker: {shape: "square" as const, size: 10}};
    await edit(() => editor.commands.setSeriesStyle(objectId, 2, updatedScatterStyle));
    expect(s.snapshot().workbook.object(objectId)?.chart?.series).toMatchObject([
      {name: "First", sourceIndex: 0, style: firstStyle}, {chartType: "line", name: "Updated area", sourceIndex: 1},
      {axisGroup: "secondary", chartType: "scatter", name: "Scatter", sourceIndex: 2, style: updatedScatterStyle, xValuesSource: range(5)},
    ]);
    // Materialization stores the already-resolved color alongside the original style.
    expect(s.snapshot().workbook.object(objectId)?.chart?.series?.[0]).toEqual({...first, color: firstStyle.line.color});
    expect(editor.read()?.series[0].color).toBe(firstStyle.line.color);
    const after = s.snapshot().workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(beforeStyle);
    expect(s.snapshot().workbook.object(objectId)?.chart?.series?.[2]?.style).toEqual(scatterStyle);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
    for (let i=0;i<5;i++) await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
    for (let i=0;i<5;i++) await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
  } finally {editor.dispose(); s.dispose();}
});
