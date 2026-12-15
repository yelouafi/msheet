import { expect, it } from "vitest";
import { createChartPointRenderViewModel as render, type ChartPointRenderData } from "../index";
const point = (index: number, numericValue: number | null) => ({index, y: {numericValue}});

it("joins categorical samples by logical index instead of compacted offset", () => {
  const data: ChartPointRenderData = {chartType: "column", categories: [{index: 0, text: "A"}, {index: 2, text: "C"}],
    series: [{name: "First", chartType: "column", sourceIndex: 3, color: "#123456", points: [point(2, 30)]},
      {name: "Second", chartType: "column", points: [point(0, 10), point(2, null)]}]};
  const before = JSON.stringify(data), model = render({data, fallbackTitle: "Chart"});
  expect(model.series.map(s => s.values)).toEqual([[null, 30], [10, null]]);
  expect(model.series[0].color).toBe("#123456");
  expect(JSON.stringify(data)).toBe(before);
});

it("preserves independent scatter samples and explicit X coordinates", () => {
  const model = render({fallbackTitle: "Chart", data: {chartType: "scatter", categories: [{index: 0, text: "A"}, {index: 1, text: "B"}, {index: 2, text: "C"}],
    series: [{name: "X", chartType: "scatter", points: [{...point(0, 10), x: {numericValue: 5}}, {...point(2, 30), x: {numericValue: 9}}]},
      {name: "Y", chartType: "scatter", points: [{...point(1, 20), x: {numericValue: 7}}]}]}});
  expect(model.series.map(s => s.values)).toEqual([[10, 30], [20]]);
  expect(model.series.map(s => s.pointIndexes)).toEqual([[0, 2], [1]]);
  expect(model.series.map(s => s.xValues)).toEqual([[5, 9], [7]]);
});

it("styles slices by the workbook-resolved category entry, never by authored position", () => {
  const data: ChartPointRenderData = {chartType: "pie", categories: [{index: 0, text: "A"}, {index: 1, text: "B", presentationIndex: 1}, {index: 3, text: "D", presentationIndex: 0}],
    series: [{name: "S", chartType: "pie", points: [point(0, 10), point(1, 20), point(3, 40)]}]};
  const line = {sheetId: "sheet-1", range: {start: {row: 9, col: 0}, end: {row: 9, col: 1}}};
  // Workbook entries also carry their line identity, which this port ignores.
  const categoryStyles = [{color: "#123456", sourceLine: line}, {fill: {color: "#abcdef"}, sourceLine: line}, {color: "#999999"}];
  const model = render({data, fallbackTitle: "Chart", chart: {type: "pie", style: {palette: ["#ff0000", "#00ff00", "#0000ff", "#ffff00"]}, categoryStyles}});
  expect(model.legendItems.map(item => [item.name, item.color])).toEqual([["A", "#ff0000"], ["B", "#abcdef"], ["D", "#123456"]]);
});

it("accepts null input and rejects ambiguous category/sample identity", () => {
  expect(render({data: null, fallbackTitle: "Empty"}).status).toBe("empty");
  const data: ChartPointRenderData = {chartType: "line", categories: [{index: 0, text: "A"}], series: [{name: "S", chartType: "line", points: [point(0, 1), point(0, 2)]}]};
  expect(() => render({data, fallbackTitle: "Invalid"})).toThrow("ordered unique");
  expect(() => render({data: {...data, categories: [...data.categories, ...data.categories]}, fallbackTitle: "Invalid"})).toThrow("unique logical");
});

it("reads only presentation fields and owns nested readonly styles", () => {
  const style = Object.freeze({palette: Object.freeze(["#123456"])});
  const chart = {type: "line" as const, title: "Owned", style,
    get source(): never {throw new Error("Workbook references must not be read");},
    get categorySource(): never {throw new Error("Workbook references must not be read");},
    series: Object.freeze([Object.freeze({sourceIndex: 0,
      style: Object.freeze({line: Object.freeze({color: "#abcdef"})}),
      get valuesSource(): never {throw new Error("Workbook references must not be read");},
    })]),
  };
  const data: ChartPointRenderData = {chartType: "line", categories: [{index: 0, text: "A"}],
    series: [{name: "S", chartType: "line", sourceIndex: 0, points: [point(0, 1)]}]};
  const model = render({chart, data, fallbackTitle: "Fallback"});
  expect(model.title).toBe("Owned");
  expect(model.series[0].color).toBe("#abcdef");
  expect(render({chart, data: null, fallbackTitle: "Fallback"}).title).toBe("Owned");
  expect(style.palette).toEqual(["#123456"]);
});

it("supplies positional labels for categorical samples absent from the label source", () => {
  const model = render({fallbackTitle: "Chart", data: {chartType: "column",
    categories: [{index: 0, text: "A"}], series: [
      {name: "S", chartType: "column", points: [point(0, 10), point(2, 30)]},
      {name: "T", chartType: "column", points: [point(0, 20), point(2, 40)]},
    ]}});
  expect(model.categories).toEqual(["A", "3"]);
  expect(model.series.map(series => series.values)).toEqual([[10, 30], [20, 40]]);
});

it("retains line-identified presentation through hidden and reordered source ordinals", () => {
  const model = render({fallbackTitle: "Lines", chart: {type: "line", series: [
    {name: "Dormant", style: {line: {color: "#aa0000", width: 2}}},
    {name: "Revenue", style: {line: {color: "#0000bb", width: 4}}},
  ]}, data: {chartType: "line", categories: [{index: 0, text: "Jan"}], series: [
    {name: "Revenue", chartType: "line", sourceIndex: 3, presentationIndex: 1, points: [point(0, 20)]},
  ]}});
  expect(model.series).toHaveLength(1);
  expect(model.series[0]).toMatchObject({name: "Revenue", values: [20], style: {line: {color: "#0000bb", width: 4}}});
});

it("keeps semantic-key line presentation entries in their own slots", () => {
  const chart = {type: "line" as const, series: [
    {sourceLine: {sheetId: "sheet-1", range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}},
      semanticKey: "msheet:source-less-bubble-pie:user-authored", style: {line: {color: "#aa0000", width: 7}}},
    {sourceLine: {sheetId: "sheet-1", range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}}, style: {line: {color: "#0000bb", width: 4}}},
  ]};
  const model = render({chart, fallbackTitle: "Chart", data: {chartType: "line", categories: [{index: 0, text: "Jan"}], series: [
    {name: "Sales", chartType: "line", sourceIndex: 0, presentationIndex: 0, points: [point(0, 10)]},
    {name: "Costs", chartType: "line", sourceIndex: 1, presentationIndex: 1, points: [point(0, 4)]},
  ]}});
  expect(model.series.map(series => ({color: series.style.line.color, width: series.style.line.width}))).toEqual([{color: "#aa0000", width: 7}, {color: "#0000bb", width: 4}]);
});
