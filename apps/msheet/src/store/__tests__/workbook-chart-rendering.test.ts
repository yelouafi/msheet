import { expect, it } from "vitest";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { createChartPointRenderViewModel } from "@msheet/charts";

it("renders retained runtime chart snapshots with split references and readonly presentation", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  const sheetId = "sheet-1";
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Category"}, {row: 0, col: 1, input: "Amount"}, {row: 0, col: 2, input: "Other"},
    {row: 1, col: 0, input: "A"}, {row: 1, col: 1, input: "=3*4"}, {row: 1, col: 2, input: "30"},
    {row: 2, col: 0, input: "B"}, {row: 2, col: 1, input: "5"}, {row: 2, col: 2, input: "9999"},
  ]});
  expect((await runtime.execute({kind: "chart.create", definition: {
    sheetId, name: "Sales", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {type: "line", title: "Retained sales", showLegend: false,
      style: {palette: ["#123456", "#654321"]},
      series: [{sourceLine: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}}, style: {line: {color: "#abcdef"}}}, {sourceLine: {sheetId, range: {start: {row: 1, col: 2}, end: {row: 1, col: 2}}}}],
      source: {kind: "range", sheetId, orientation: "columns", areas: [
        {start: {row: 0, col: 0}, end: {row: 1, col: 2}},
        {start: {row: 2, col: 0}, end: {row: 2, col: 1}},
      ]}},
  }})).status).toBe("committed");
  const before = runtime.snapshot(), object = before.object("object-1");
  if (object?.kind !== "chart") throw new Error("Expected chart");
  const input = {chart: object.chart, data: before.chartData(object.id), fallbackTitle: object.name};
  const retained = createChartPointRenderViewModel(input);
  expect(retained.title).toBe("Retained sales");
  expect(retained.showLegend).toBe(false);
  expect(retained.series.map(series => series.values)).toEqual([[12, 5], [30, null]]);
  expect(retained.series[0].color).toBe("#abcdef");
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "99"}]});
  expect(createChartPointRenderViewModel(input)).toEqual(retained);
  expect(createChartPointRenderViewModel({...input, data: runtime.snapshot().chartData(object.id)}).series[0].values).toEqual([99, 5]);
});

it("renders implicit scatter X from numeric categories without shifting hidden samples", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  const sheetId = "sheet-1";
  await runtime.execute({kind: "sheet.create", name: "Coordinates"});
  for (const [id, values] of [[sheetId, [2, 5, 8]], ["sheet-2", [1, 10, 1000]]] as const) {
    await runtime.execute({kind: "cells.write", sheetId: id, writes: values.map((value, row) => ({row, col: 0, input: String(value)}))});
  }
  const reference = (id: string) => ({sheetId: id, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}});
  await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Scatter", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {type: "scatter", categorySource: reference("sheet-2"), dataOptions: {includeHiddenRows: false}, series: [{valuesSource: reference(sheetId)}]},
  }});
  const before = runtime.snapshot();
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: "sheet-2", axis: "row", writes: [{index: 1, hidden: true}]});
  const data = runtime.snapshot().chartData("object-1");
  expect(data?.categories.map(c => [c.index, c.text])).toEqual([[0, "1"], [2, "1000"]]);
  const model = createChartPointRenderViewModel({data, fallbackTitle: "Scatter"});
  expect(model.series[0].values).toEqual([2, 8]);
  expect(model.series[0].pointIndexes).toEqual([0, 2]);
  if (model.kind !== "scatter") throw new Error("Expected scatter rendering");
  expect(model.scatterSeries[0].points.filter(point => point.value !== null).map(point => [point.xValue, point.value]))
    .toEqual([[1, 2], [1000, 8]]);
  expect(before.chartData("object-1")?.series[0].points.map(p => p.y.numericValue)).toEqual([2, 5, 8]);
});

it("inherits chart number formats from exact reordered cross-sheet sample provenance", async () => {
  const {getWorkbookChartValueDisplayFormat} = await import("@msheet/session");
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Other"});
  for (const id of ["sheet-1", "sheet-2"]) await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "10"}]});
  await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {displayFormat: "0.00"}}]});
  await runtime.execute({kind: "cells.format", sheetId: "sheet-2", writes: [{row: 0, col: 0, format: {displayFormat: "0%"}}]});
  const ref = (sheetId: string) => ({sheetId, range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}});
  await runtime.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Chart", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {series: [{valuesSource: ref("sheet-2")}, {valuesSource: ref("sheet-1")}]}}});
  const before = runtime.snapshot();
  expect(getWorkbookChartValueDisplayFormat(before, "object-1")).toBe("0%");
  await runtime.execute({kind: "cells.format", sheetId: "sheet-2", writes: [{row: 0, col: 0, format: {displayFormat: "0.000"}}]});
  expect(getWorkbookChartValueDisplayFormat(runtime.snapshot(), "object-1")).toBe("0.000");
  expect(getWorkbookChartValueDisplayFormat(before, "object-1")).toBe("0%");
});
