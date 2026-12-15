import {createChartPointRenderViewModel} from "@msheet/charts";
import {expect, it} from "vitest";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookChartSeriesReadModel} from "../workbook-chart-series-read-model";
import {getWorkbookChartPanelReadModel} from "../workbook-chart-panel-read-model";
const sheetId = "sheet-1", objectId = "object-1";
const range = (r: number, c: number, er = r, ec = c) => ({start: {row: r, col: c}, end: {row: er, col: ec}});
const line = (c: number, r = 1, end = 2) => ({sheetId, range: range(r, c, end, c)});
const target = (s: ReturnType<typeof createWorkbookSession>) => ({sheetId, objectId, expectedRevision: s.snapshot().workbook.revision});
async function fixture(sparse = false, named = false, table?: "omitted" | "explicit") {
  const s = createWorkbookSession({rows: 20, cols: 20}, () => {});
  await s.pasteText("Month\tSales\tCosts\tSize\nJan\t10\t4\t100\nFeb\t20\t6\t200");
  if (named) await s.execute({kind: "name.setRange", name: "Data", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 3}});
  if (table) expect((await s.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 2}})).status).toBe("committed");
  expect((await s.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 1,
    anchor: {cell: {row: 8, col: 8}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {type: "column",
      source: table ? {kind: "table", tableId: "table-1", orientation: "columns", ...(table === "explicit" ? {columnIds: ["column_1", "column_2", "column_3"]} : {})}
        : named ? {kind: "namedRange", name: "Data", orientation: "columns"} : {kind: "range", sheetId, orientation: "columns",
        ...(sparse ? {areas: [range(0, 0, 2, 1), range(0, 2, 1, 2)]} : {range: range(0, 0, 2, 2)})}}}})).status).toBe("committed");
  return s;
}
async function historyAndReload(s: ReturnType<typeof createWorkbookSession>, before: ReturnType<ReturnType<typeof createWorkbookSession>["snapshot"]>["workbook"]) {
  const after = s.snapshot().workbook;
  await s.undo();
  expect(s.snapshot().workbook.document()).toEqual(before.document());
  expect(s.snapshot().workbook.chartData(objectId)).toEqual(before.chartData(objectId));
  await s.redo();
  expect(s.snapshot().workbook.document()).toEqual(after.document());
  expect(s.snapshot().workbook.chartData(objectId)).toEqual(after.chartData(objectId));
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  expect(loaded.runtime.snapshot().document()).toEqual(after.document());
  expect(loaded.runtime.snapshot().chartData(objectId)).toEqual(after.chartData(objectId));
  expect(loaded.runtime.snapshot().chartSeriesDefinitions(objectId)).toEqual(after.chartSeriesDefinitions(objectId));
  loaded.runtime.dispose();
}
it.each(["range", "omitted", "explicit"] as const)("materializes lines on rename and preserves series and panel values through insertion and undo (%s)", async source => {
  const s = await fixture(false, false, source === "range" ? undefined : source);
  const implicit = s.snapshot().workbook;
  expect((await s.execute({kind: "session.setChartSeriesName", ...target(s), seriesIndex: 0, input: {kind: "text", text: "Revenue"}})).status).toBe("committed");
  expect(s.snapshot().workbook.object(objectId)?.chart?.series?.map(spec => ({sourceLine: spec.sourceLine, sourceIndex: spec.sourceIndex}))).toEqual([
    {sourceLine: line(1), sourceIndex: undefined}, {sourceLine: line(2), sourceIndex: undefined},
  ]);
  expect(s.snapshot().workbook.chartData(objectId)?.series.map(item => [item.name, item.points.map(p => p.y.numericValue)])).toEqual([["Revenue", [10, 20]], ["Costs", [4, 6]]]);
  await historyAndReload(s, implicit);
  const renamed = s.snapshot().workbook.document();
  expect((await s.execute({kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "insert", index: 2, count: 1})).status).toBe("committed");
  expect(s.snapshot().workbook.chartData(objectId)?.series.map(item => item.points.map(p => p.y.numericValue))).toEqual([[10, 20], [4, 6]]);
  expect(getWorkbookChartSeriesReadModel(s.snapshot(), objectId)?.items.map(item => [item.name, item.valuesSource])).toEqual([["Revenue", line(1)], ["Costs", line(3)]]);
  expect(getWorkbookChartPanelReadModel(s.snapshot(), objectId)?.series.map(item => [item.name, item.valuesRangeText, item.sourceIndex])).toEqual([["Revenue", "B2:B3", 0], ["Costs", "D2:D3", source === "explicit" ? 1 : 2]]);
  const after = s.snapshot().workbook;
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  expect(loaded.runtime.snapshot().document()).toEqual(after.document());
  expect(loaded.runtime.snapshot().chartData(objectId)).toEqual(after.chartData(objectId));
  expect(loaded.runtime.snapshot().chartSeriesDefinitions(objectId)).toEqual(after.chartSeriesDefinitions(objectId));
  loaded.runtime.dispose();
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(renamed);
  expect(s.snapshot().workbook.chartData(objectId)?.series.map(item => [item.name, item.points.map(p => p.y.numericValue)])).toEqual([["Revenue", [10, 20]], ["Costs", [4, 6]]]);
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.document());
  expect(s.snapshot().workbook.chartData(objectId)).toEqual(after.chartData(objectId));
  await s.undo(); await s.undo(); expect(s.snapshot().workbook.document()).toEqual(implicit.document());
  expect(s.snapshot().workbook.chartData(objectId)).toEqual(implicit.chartData(objectId));
  s.dispose();
});
it("materializes sparse source lines from real samples only and survives insert", async () => {
  const s = await fixture(true);
  expect((await s.execute({kind: "session.setChartSeriesName", ...target(s), seriesIndex: 1, input: {kind: "text", text: "Expenses"}})).status).toBe("committed");
  expect(s.snapshot().workbook.object(objectId)?.chart?.series?.map(spec => spec.sourceLine)).toEqual([line(1), line(2, 1, 1)]);
  const before = s.snapshot().workbook;
  expect((await s.execute({kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "insert", index: 2, count: 1})).status).toBe("committed");
  expect(s.snapshot().workbook.chartData(objectId)?.series.map(item => [item.name, item.points.map(p => p.y.numericValue)])).toEqual([["Sales", [10, 20]], ["Expenses", [4, null]]]);
  await historyAndReload(s, before); s.dispose();
});
it("rejects duplicate coordinates despite different category extents", async () => {
  const s = await fixture(), before = s.snapshot().workbook.document();
  expect((await s.execute({kind: "session.setChartDataConfiguration", ...target(s), categorySource: null,
    series: [{sourceLine: line(1)}, {sourceLine: line(1, 2, 2)}]})).status).toBe("rejected");
  expect(s.snapshot().workbook.document()).toEqual(before); s.dispose();
});
it("converts sourceLine to sourceIndex when changing into the bubble class", async () => {
  const s = await fixture(false, true);
  await s.execute({kind: "session.setChartSeriesName", ...target(s), seriesIndex: 0, input: {kind: "text", text: "Revenue"}});
  const object = s.snapshot().workbook.object(objectId)!;
  expect((await s.execute({kind: "chart.update", objectId, definition: {sheetId, name: object.name, anchor: object.anchor, zIndex: object.zIndex,
    chart: {...JSON.parse(JSON.stringify(object.chart)), series: [...object.chart!.series!, {sourceLine: line(9)}]}}})).status).toBe("committed");
  const before = s.snapshot().workbook;
  expect((await s.execute({kind: "session.setChartType", ...target(s), chartType: "bubble"})).status).toBe("committed");
  expect(s.snapshot().workbook.object(objectId)?.chart?.series?.map(spec => [spec.sourceIndex, spec.sourceLine])).toEqual([[0, undefined], [1, undefined], [2, undefined]]);
  await historyAndReload(s, before); s.dispose();
});
it("converts sourceIndex to sourceLine when changing out of the bubble class and drops unresolved entries", async () => {
  const s = await fixture(false, true), object = s.snapshot().workbook.object(objectId)!;
  expect((await s.execute({kind: "chart.update", objectId, definition: {sheetId, name: object.name, anchor: object.anchor, zIndex: object.zIndex,
    chart: {...JSON.parse(JSON.stringify(object.chart)), type: "bubble", series: [{sourceIndex: 2}, {sourceIndex: 0, name: "Revenue"}, {sourceIndex: 99}]}}})).status).toBe("committed");
  const before = s.snapshot().workbook;
  expect((await s.execute({kind: "session.setChartType", ...target(s), chartType: "column"})).status).toBe("committed");
  expect(s.snapshot().workbook.object(objectId)?.chart?.series).toEqual([{sourceLine: line(3)}, {sourceLine: line(1), name: "Revenue"}]);
  expect(s.snapshot().workbook.chartData(objectId)?.series.map(item => item.points.map(p => p.y.numericValue))).toEqual([[100, 200], [10, 20]]);
  await historyAndReload(s, before); s.dispose();
});

for (const chartType of ["column", "bubble"] as const) for (const removal of ["structure", "cell shift", "sheet"] as const) {
  it(`detaches bubble-layout ordinals after Bubble to ${chartType} conversion by ${removal}`, async () => {
    const s = await fixture(), object = s.snapshot().workbook.object(objectId)!;
    expect((await s.execute({kind: "chart.update", objectId, definition: {sheetId, name: object.name, anchor: object.anchor, zIndex: object.zIndex,
      chart: {type: "bubble", source: {kind: "range", sheetId, orientation: "columns", layout: "bubble", range: range(0, 0, 2, 3)},
        series: [{sourceIndex: 0}, {sourceIndex: 1}, {sourceIndex: 2}]}}})).status).toBe("committed");
    if (chartType === "column") expect((await s.execute({kind: "session.setChartType", ...target(s), chartType})).status).toBe("committed");
    expect(s.snapshot().workbook.object(objectId)?.chart?.series).toEqual([{sourceIndex: 0}, {sourceIndex: 1}, {sourceIndex: 2}]);
    if (removal === "sheet") {
      expect((await s.execute({kind: "sheet.create", name: "Host"})).status).toBe("committed");
      const chart = s.snapshot().workbook.object(objectId)!;
      expect((await s.execute({kind: "chart.update", objectId, definition: {sheetId: "sheet-2", name: chart.name, anchor: chart.anchor,
        zIndex: chart.zIndex, chart: JSON.parse(JSON.stringify(chart.chart))}})).status).toBe("committed");
    }
    const before = s.snapshot().workbook;
    expect((await s.execute(removal === "sheet" ? {kind: "sheet.delete", sheetId}
      : removal === "cell shift" ? {kind: "range.shiftCells", sheetId, axis: "column", operation: "delete", range: range(0, 0, 2, 3)}
        : {kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "delete", index: 0, count: 4})).status).toBe("committed");
    expect(s.snapshot().workbook.object(objectId)?.chart).toEqual({type: chartType, series: []});
    expect(s.snapshot().workbook.chartData(objectId)).toBeNull();
    await historyAndReload(s, before); s.dispose();
  });
}
it.each([false, true])("preserves cross-sheet named series on color and rename edits with history and reload (other-sheet identity: %s)", async otherSheetIdentity => {
  const s = await fixture();
  expect((await s.execute({kind: "sheet.create", name: "Other"})).status).toBe("committed");
  expect((await s.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "Feb"}, {row: 0, col: 1, input: "20"}]})).status).toBe("committed");
  expect((await s.execute({kind: "name.setFormula", name: "AcrossSheets", sheetId, baseCell: {row: 0, col: 0},
    refersTo: "=('Sheet1'!$A$1:$B$2,'Other'!$A$1:$B$1)"})).status).toBe("committed");
  const object = s.snapshot().workbook.object(objectId)!;
  expect((await s.execute({kind: "chart.update", objectId, definition: {sheetId, name: object.name, anchor: object.anchor, zIndex: object.zIndex,
    chart: {type: "column", source: {kind: "namedRange", name: "AcrossSheets", orientation: "columns"},
      ...(otherSheetIdentity ? {series: [{sourceLine: {sheetId: "sheet-2", range: range(0, 1)}}]} : {})}}})).status).toBe("committed");
  expect(s.snapshot().workbook.chartData(objectId)?.series.map(series => series.points.map(p => p.y.numericValue))).toEqual([[10, 20]]);
  expect(s.snapshot().workbook.chartSeriesDefinitions(objectId)?.seriesNames).toEqual(["Sales"]);
  for (const kind of ["color", "name"] as const) {
    const before = s.snapshot().workbook;
    expect((await s.execute(kind === "color"
      ? {kind: "session.patchChartSeriesPresentation", ...target(s), target: {kind: "series", index: 0}, patch: {color: "#123456"}}
      : {kind: "session.setChartSeriesName", ...target(s), seriesIndex: 0, input: {kind: "text", text: "Revenue"}})).status).toBe("committed");
    expect(s.snapshot().workbook.object(objectId)?.chart?.series).toEqual([
      {sourceLine: otherSheetIdentity ? {sheetId: "sheet-2", range: range(0, 1)} : line(1, 1, 1), color: "#123456", ...(kind === "name" ? {name: "Revenue"} : {})},
    ]);
    expect(s.snapshot().workbook.chartData(objectId)?.series.map(series => [series.name, series.color, series.points.map(p => p.y.numericValue)]))
      .toEqual([[kind === "name" ? "Revenue" : "Sales", "#123456", [10, 20]]]);
    await historyAndReload(s, before);
  }
  s.dispose();
});
it("renders semantic-key source lines with their own styles through type conversion and history", async () => {
  const s = await fixture(), object = s.snapshot().workbook.object(objectId)!;
  expect((await s.execute({kind: "chart.update", objectId, definition: {sheetId, name: object.name, anchor: object.anchor, zIndex: object.zIndex,
    chart: {...JSON.parse(JSON.stringify(object.chart)), type: "line", series: [
      {sourceLine: line(1), semanticKey: "msheet:source-less-bubble-pie:user-authored", style: {line: {color: "#aa0000", width: 7}}},
      {sourceLine: line(2), style: {line: {color: "#0000bb", width: 4}}},
    ]}}})).status).toBe("committed");
  const assertStyles = () => {
    const workbook = s.snapshot().workbook;
    const model = createChartPointRenderViewModel({data: workbook.chartData(objectId), chart: workbook.object(objectId)?.chart, fallbackTitle: "Chart"});
    expect(model.series.map(series => ({color: series.style.line.color, width: series.style.line.width}))).toEqual([{color: "#aa0000", width: 7}, {color: "#0000bb", width: 4}]);
  };
  assertStyles(); const before = s.snapshot().workbook;
  expect((await s.execute({kind: "session.setChartType", ...target(s), chartType: "column"})).status).toBe("committed");
  assertStyles(); const after = s.snapshot().workbook.document();
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.document()); assertStyles();
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after); assertStyles();
  await historyAndReload(s, before); s.dispose();
});

it.each(["cell shift", "move"] as const)("retires a sparse source line split by %s with exact history and native reload", async operation => {
  const s = createWorkbookSession({rows: 20, cols: 20}, () => {});
  await s.pasteText("Month\tSales\tx\tCosts\nJan\t10\tx\t4\nFeb\t20\tx\t6\nMar\t30\tx\t8");
  expect((await s.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 1,
    anchor: {cell: {row: 8, col: 8}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {type: "column",
      source: {kind: "range", sheetId, orientation: "columns", areas: [range(0, 0, 3, 1), range(0, 3, 1, 3), range(3, 3)]}}}})).status).toBe("committed");
  expect((await s.execute({kind: "session.setChartSeriesName", ...target(s), seriesIndex: 0, input: {kind: "text", text: "Revenue"}})).status).toBe("committed");
  const before = s.snapshot().workbook;
  expect((await s.execute(operation === "cell shift"
    ? {kind: "range.shiftCells", sheetId, axis: "column", operation: "insert", range: range(3, 3)}
    : {kind: "range.move", sourceSheetId: sheetId, targetSheetId: sheetId, sourceRange: range(3, 3), targetStart: {row: 3, col: 6}})).status).toBe("committed");
  const after = s.snapshot().workbook;
  expect(() => after.chartData(objectId)).not.toThrow();
  expect(after.chartData(objectId)?.series.map(series => [series.name, series.points.map(point => point.y.numericValue)]))
    .toEqual([["Revenue", [10, 20, 30]]]);
  expect(before.object(objectId)?.chart?.series).toEqual([
    {sourceLine: line(1, 1, 3), color: "#4285f4", name: "Revenue"}, {sourceLine: line(3, 1, 3), color: "#34a853"},
  ]);
  expect(after.document().sheetObjects[objectId].chart).toEqual({type: "column",
    source: {kind: "range", sheetId, orientation: "columns", areas: [range(0, 0, 3, 1), range(0, 3, 1, 3), range(3, operation === "cell shift" ? 4 : 6)]},
    series: [{sourceLine: line(1, 1, 3), color: "#4285f4", name: "Revenue"}],
  });
  await historyAndReload(s, before); s.dispose();
});
