import {expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createChartPointRenderViewModel} from "@msheet/charts";
import {createWorkbookSession, createWorkbookChartEditor} from "../runtime";
const types = ["column", "bar", "line", "area", "scatter", "doughnut"] as const;
const sheetId = "sheet-1", objectId = "object-1";
async function fixture(type: typeof types[number]) {
  const s = createWorkbookSession({rows: 12, cols: 10}, error => {throw error;});
  try {
    await s.pasteText("Category\tHidden\tVisible\tX\nA\t10\t100\t1\nB\t20\t200\t2\nC\t30\t300\t3");
    const xValuesSource = {sheetId, range: {start: {row: 1, col: 3}, end: {row: 3, col: 3}}};
    expect(await s.execute({kind: "chart.create", definition: {sheetId, name: "Invariant chart", zIndex: 0,
      anchor: {cell: {row: 0, col: 6}, offsetX: 12, offsetY: 12, width: 420, height: 260},
      chart: {type, dataOptions: {includeHiddenColumns: false},
        source: {kind: "range", sheetId, orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}},
        series: [
          {color: "#aa0000", name: "Hidden", sourceLine: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 3, col: 1}}}, style: {line: {color: "#bb0000", width: 2}}, ...(type === "scatter" ? {xValuesSource} : {})},
          {color: "#0000aa", name: "Visible", sourceLine: {sheetId, range: {start: {row: 1, col: 2}, end: {row: 3, col: 2}}}, style: {line: {color: "#0000bb", width: 4}}, ...(type === "scatter" ? {xValuesSource} : {})},
        ]}}})).toMatchObject({status: "committed"});
    const editor = createWorkbookChartEditor(s, objectId);
    const render = () => {
      const chart = s.snapshot().workbook.object(objectId)?.chart;
      return createChartPointRenderViewModel({data: s.snapshot().workbook.chartData(objectId), fallbackTitle: "Invariant chart",
        chart: {type: chart?.type, series: chart?.series?.map(({color, name, sourceIndex, style}) => ({color, name, sourceIndex, style}))}});
    };
    return {s, editor, render};
  } catch (error) {s.dispose(); throw error;}
}
it.each(types)("%s retains original durable series color and style through visibility and history", async type => {
  const {s, editor, render} = await fixture(type);
  try {
    expect(await s.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 1, hidden: true}]})).toMatchObject({status: "committed"});
    const data = s.snapshot().workbook.chartData(objectId);
    expect(data?.series).toMatchObject([{color: "#0000aa", name: "Visible", presentationIndex: 1, sourceIndex: 1}]);
    expect(data?.series[0].points.map(point => point.y.numericValue)).toEqual([100, 200, 300]);
    expect(render().series).toMatchObject([{color: "#0000aa", name: "Visible", style: {line: {color: "#0000bb", width: 4}}}]);
    // Current editor includes hidden definitions; use the displayed durable index.
    const model = editor.read();
    expect(model?.series).toMatchObject([
      {index: 0, name: "Hidden", color: "#aa0000", style: {line: {color: "#bb0000", width: 2}}},
      {index: 1, name: "Visible", color: "#0000aa", style: {line: {color: "#0000bb", width: 4}}},
    ]);
    const before = s.snapshot().workbook.document();
    expect(await editor.commands.setSeriesColor(objectId, 1, "#123456")).toBe(true);
    expect(s.snapshot().workbook.object(objectId)?.chart?.series?.map(series => series.color)).toEqual(["#aa0000", "#123456"]);
    expect(render().series[0]?.color).toBe("#123456");
    const after = s.snapshot().workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
    expect(render().series[0]?.color).toBe("#0000aa");
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
    expect(render().series[0]?.color).toBe("#123456");
  } finally {editor.dispose(); s.dispose();}
});
it.each(types)("%s survives the original visible-series Pie round-trip with dormant series and exact history", async type => {
  const {s, editor} = await fixture(type);
  try {
    await s.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 1, hidden: true}]});
    const before = s.snapshot().workbook.document(); editor.read();
    expect(await editor.commands.setType(objectId, "pie")).toBe(true);
    expect(s.snapshot().workbook.chartData(objectId)?.series.map(series => series.name)).toEqual(["Visible"]);
    expect(s.snapshot().workbook.object(objectId)?.chart?.series).toHaveLength(2);
    const pie = s.snapshot().workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(pie);
    await s.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 1, hidden: false}]});
    const shown = s.snapshot().workbook.document(); editor.read();
    expect(await editor.commands.setType(objectId, type)).toBe(true);
    expect(s.snapshot().workbook.chartData(objectId)?.series.map(series => ({color: series.color, name: series.name})))
      .toEqual([{color: "#0000aa", name: "Visible"}, {color: "#aa0000", name: "Hidden"}]);
    const restored = s.snapshot().workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(shown);
    expect(s.snapshot().workbook.object(objectId)?.chart?.type).toBe("pie");
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(restored);
    expect(s.snapshot().workbook.chartData(objectId)?.series.map(series => series.name)).toEqual(["Visible", "Hidden"]);
  } finally {editor.dispose(); s.dispose();}
});
it("preserves the original sourceful user-authored Bubble/Pie semantic key through history", async () => {
  const {s, editor} = await fixture("line");
  try {
    const object = s.snapshot().workbook.object(objectId);
    if (!object || object.kind !== "chart") throw Error("Expected chart");
    const originalSource = object.chart?.source;
    if (originalSource?.kind !== "range" || !originalSource.range) throw Error("Expected original range source");
    const semanticKey = "msheet:source-less-bubble-pie:user-authored";
    expect(await s.execute({kind: "chart.update", objectId, definition: {sheetId, name: object.name,
      anchor: object.anchor, zIndex: object.zIndex, chart: {type: "pie", dataOptions: {...object.chart?.dataOptions},
        source: {kind: "range", sheetId: originalSource.sheetId, orientation: originalSource.orientation, range: {start: {...originalSource.range.start}, end: {...originalSource.range.end}}},
        series: [{semanticKey, sourceLine: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 3, col: 1}}}}, {sourceLine: {sheetId, range: {start: {row: 1, col: 2}, end: {row: 3, col: 2}}}}]}}}))
      .toMatchObject({status: "committed"});
    const before = s.snapshot().workbook.document(); editor.read();
    expect(await editor.commands.setType(objectId, "bubble")).toBe(true);
    // Current type conversion records range layout explicitly while preserving the source and key.
    expect(s.snapshot().workbook.object(objectId)?.chart).toMatchObject({type: "bubble",
      series: [{semanticKey, sourceIndex: 0}, {sourceIndex: 1}], source: {...originalSource, layout: "bubble"}});
    const after = s.snapshot().workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
    expect(s.snapshot().workbook.object(objectId)?.chart).toMatchObject({type: "pie",
      series: [{semanticKey, sourceLine: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 3, col: 1}}}}, {sourceLine: {sheetId, range: {start: {row: 1, col: 2}, end: {row: 3, col: 2}}}}], source: originalSource});
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
    expect(s.snapshot().workbook.object(objectId)?.chart?.series?.[0].semanticKey).toBe(semanticKey);
  } finally {editor.dispose(); s.dispose();}
});
