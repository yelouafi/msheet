import { expect, it } from "vitest";
import { createChartPointRenderViewModel, createChartRenderViewModel } from "../index";
import type { ChartSheetObjectSpec, ResolvedChartData } from "@msheet/core/types";
import type { ChartPointRenderData } from "../index";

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
    {semanticKey: "pear", sourceIndex: 4, name: "Pears", style: {fill: {color: "#abcdef"}}},
  ]}, data: {source, categories: ["East"], series: [
    {name: "Pears", semanticKey: "pear", sourceIndex: 4, presentationIndex: 0, values: [20]},
  ]}},
];

// Independent point-contract fixtures keep the original rendering obligations
// without reproducing the retired session conversion algorithm.
const pointExamples: ChartPointRenderData[] = [
  {chartType: "line", categories: [{index: 0, text: "A"}, {index: 2, text: "C"}], series: [
    {name: "S", chartType: "line", points: [{index: 0, y: {numericValue: 10}}, {index: 2, y: {numericValue: null}}]},
  ]},
  {chartType: "scatter", categories: [{index: 0, text: "A"}, {index: 1, text: "B"}, {index: 2, text: "C"}], series: [
    {name: "S", chartType: "scatter", points: [{index: 0, y: {numericValue: 10}, x: {numericValue: 3}}, {index: 2, y: {numericValue: 30}, x: {numericValue: 7}}]},
    {name: "T", chartType: "scatter", points: [{index: 1, y: {numericValue: 20}, x: {numericValue: 5}}]},
  ]},
  {chartType: "bubble", categories: [{index: 0, text: "A"}, {index: 1, text: "B"}], series: [
    {name: "S", chartType: "bubble", points: [
      {index: 0, y: {numericValue: 10}, x: {numericValue: 1}, bubbleSize: {numericValue: 5}},
      {index: 1, y: {numericValue: 20}, x: {numericValue: 2}, bubbleSize: {numericValue: null}},
    ]},
  ]},
  {chartType: "column", categories: [{index: 0, text: "East"}], series: [
    {name: "Pears", chartType: "column", semanticKey: "pear", sourceIndex: 4, presentationIndex: 0,
      points: [{index: 0, y: {numericValue: 20}}]},
  ]},
];

for (const [index, {name, chart, data}] of examples.entries()) it(`preserves print rendering for ${name}`, () => {
  const points = pointExamples[index]!;
  const before = JSON.stringify({data, points});
  const expected = createChartRenderViewModel({chart, data, fallbackTitle: "Chart"});
  // The point contract makes formerly implicit type/position metadata explicit.
  // Every plotted primitive, axis, label and style must otherwise match exactly.
  for (const series of expected.series) {
    series.chartType ??= chart.type ?? "column";
    if (series.chartType === "scatter" || series.chartType === "bubble") {
      series.pointIndexes ??= series.values.map((_, index) => index);
    }
  }
  const actual = createChartPointRenderViewModel({chart, data: points, fallbackTitle: "Chart"});
  expect(actual).toEqual(expected);
  if (name === "stable semantic presentation") {
    expect(actual.series.map(series => series.color)).toEqual(["#abcdef"]);
  }
  expect(JSON.stringify({data, points})).toBe(before);
});

it("preserves unresolved chart rendering", () => {
  expect(createChartPointRenderViewModel({data: null, fallbackTitle: "Chart"}))
    .toEqual(createChartRenderViewModel({data: null, fallbackTitle: "Chart"}));
});

it("retains samples beyond a short explicit category source", () => {
  const data: ChartPointRenderData = {chartType: "column",
    categories: [{index: 0, text: "A"}, {index: 1, text: "B"}], series: [{name: "S", chartType: "column", points: [
      {index: 0, y: {numericValue: 10}}, {index: 1, y: {numericValue: 20}}, {index: 2, y: {numericValue: 30}},
    ]}]};
  const model = createChartPointRenderViewModel({data, fallbackTitle: "Chart"});
  expect(model.series[0].values).toEqual([10, 20, 30]);
  expect(model.categories).toEqual(["A", "B", "3"]);
});
