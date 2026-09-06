import { expect, it } from "vitest";
import { createChartPointRenderViewModel, createChartRenderViewModel } from "@msheet/charts";
import type { ChartSheetObjectSpec, ResolvedChartData } from "@msheet/core/types";
import { legacyChartPointData } from "../legacy-chart-point-data";

const source: ResolvedChartData["source"] = {kind: "range", sheetId: "sheet-1", orientation: "columns",
  range: {start: {row: 0, col: 0}, end: {row: 4, col: 2}}};
const examples: {name: string; chart: ChartSheetObjectSpec; data: ResolvedChartData}[] = [
  {name: "filtered categorical indices and blanks", chart: {type: "line"}, data: {source,
    categories: ["A", "C"], categoryIndexes: [0, 2], series: [{name: "S", values: [10, null]}]}},
  {name: "independent scatter positions", chart: {type: "scatter"}, data: {source,
    categories: ["A", "B", "C"], series: [
      {name: "S", pointIndexes: [0, 2], values: [10, 30], xValues: [3, 7]},
      {name: "T", pointIndexes: [1], values: [20], xValues: [5]},
    ]}},
  {name: "bubble sizes and missing samples", chart: {type: "bubble"}, data: {source,
    categories: ["A", "B"], series: [{name: "S", values: [10, 20], xValues: [1, 2], bubbleSizes: [5, null]}]}},
  {name: "stable semantic presentation", chart: {type: "column", series: [
    {semanticKey: "pear", name: "Pears", style: {fill: {color: "#abcdef"}}},
  ]}, data: {source, categories: ["East"], series: [
    {name: "Pears", semanticKey: "pear", sourceIndex: 4, presentationIndex: 0, values: [20]},
  ]}},
];

for (const {name, chart, data} of examples) it(`preserves print rendering for ${name}`, () => {
  const before = JSON.stringify(data);
  const points = legacyChartPointData(data, chart.type);
  const expected = createChartRenderViewModel({chart, data, fallbackTitle: "Chart"});
  // The point contract makes formerly implicit type/position metadata explicit.
  // Every plotted primitive, axis, label and style must otherwise match exactly.
  for (const series of expected.series) {
    series.chartType ??= chart.type ?? "column";
    if (series.chartType === "scatter" || series.chartType === "bubble") {
      series.pointIndexes ??= series.values.map((_, index) => index);
    }
  }
  expect(createChartPointRenderViewModel({chart, data: points, fallbackTitle: "Chart"})).toEqual(expected);
  expect(JSON.stringify(data)).toBe(before);
  data.series[0].values[0] = 999;
  expect(points?.series[0].points[0].y.numericValue).not.toBe(999);
});

it("preserves unresolved chart data", () => expect(legacyChartPointData(null)).toBeNull());

it("retains samples beyond a short explicit category source", () => {
  const data = legacyChartPointData({source, categories: ["A", "B"], series: [{name: "S", values: [10, 20, 30]}]});
  const model = createChartPointRenderViewModel({data, fallbackTitle: "Chart"});
  expect(model.series[0].values).toEqual([10, 20, 30]);
  expect(model.categories).toEqual(["A", "B", "3"]);
});
