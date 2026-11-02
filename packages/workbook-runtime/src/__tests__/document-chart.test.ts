import { expect, it, vi } from "vitest";
import { decodeDocumentChart } from "../features/document-chart";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const context = {sheetId: "s", sheets: {s: {gridRows: 10, gridCols: 10}}, tables: {}, names: {}, pivots: {p: {id: "p"}}};
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const range = {sheetId: "s", range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}};
const cell = {sheetId: "s", cell: {row: 0, col: 0}};
const decode = (input: unknown) => decodeDocumentChart(input, context, budget());

it("owns a complete authored chart without trimming text or adding defaults", () => {
  const input = {type: "scatter", source: {kind: "range", orientation: "columns", ...range}, categorySource: range,
    series: [{name: " A ", valuesSource: range, xValuesSource: range, nameSource: cell, axisGroup: "secondary"}],
    categoryStyles: [{fill: {color: "#112233"}, sourceLine: {sheetId: "s", range: {start: {row: 1, col: 0}, end: {row: 1, col: 1}}}}], seriesStyles: [{line: {width: 0.5}}], style: {palette: ["#112233"]},
    axes: {primaryCategory: {axisType: "date", labelRotation: -90, title: {text: " Dates ", source: cell}},
      primaryValue: {minimum: -1, maximum: 100, majorUnit: 0.5, minorUnit: 0.1, crossesAt: 0, numberFormat: "0.00", reverse: false,
        majorGridlines: {line: {dash: "dot"}}, minorGridlines: {}}, secondaryValue: {logarithmic: true, logBase: 2, position: "right"}},
    legend: {overlay: false, position: "topRight", style: {bold: false}}, title: " Title ", titleOptions: {position: "overlay", source: cell},
    dataLabels: false, dataLabelOptions: {position: "callout", separator: " / ", numberFormat: "0", showCategoryName: false,
      showLegendKey: true, showPercentage: false, showSeriesName: true, showValue: true, style: {italic: false}},
    dataOptions: {blankCellMode: "connect", includeFilteredRows: false, includeHiddenRows: true, includeHiddenColumns: false},
    pivotChart: false, showCategoryAxis: false, showValueAxis: true, showGridlines: false, showTitle: true, showLegend: false};
  const output = decode(input); expect(output).toEqual(input);
  input.style.palette[0] = "#ffffff";
  expect(output.style?.palette).toEqual(["#112233"]); expect(Object.isFrozen(output.axes?.primaryValue)).toBe(true);
  expect(decode({})).toEqual({});
});

it("enforces PivotChart source ownership while retaining ordinary unresolved sources", () => {
  expect(decode({source: {kind: "pivotTableResult", orientation: "columns", pivotTableId: "retired"}})).toMatchObject({source: {pivotTableId: "retired"}});
  expect(decode({pivotChart: true, source: {kind: "pivotTableResult", orientation: "columns", pivotTableId: "p"}})).toMatchObject({pivotChart: true});
  expect(decode({pivotChart: true, series: [{sourceIndex: 0}]})).toEqual({pivotChart: true, series: [{sourceIndex: 0}]});
  expect(() => decode({pivotChart: true, source: {kind: "pivotTableResult", orientation: "columns", pivotTableId: "retired"}})).toThrow("Missing");
});

it("rejects invalid axis, label, legend and title options instead of normalizing them", () => {
  for (const axis of [{labelRotation: 91}, {logBase: 1}, {majorUnit: 0}, {minorUnit: -1}, {minimum: NaN},
    {maximum: Infinity}, {crossesAt: "middle"}, {reverse: 1}, {axisType: "log"}]) {
    expect(() => decode({axes: {primaryValue: axis}})).toThrow(TypeError);
  }
  for (const input of [{legend: {position: "center"}}, {titleOptions: {position: "below"}},
    {dataOptions: {blankCellMode: "skip"}}, {dataLabelOptions: {showValue: 1}}, {dataLabelOptions: {position: "left"}},
    {axes: {primaryValue: {title: {source: {...cell, sheetId: "missing"}}}}}, {showTitle: null}, {unknown: true}]) expect(() => decode(input)).toThrow(TypeError);
});

it("rejects nested getters, sparse style lists and shared-budget exhaustion", () => {
  const getter = vi.fn(() => 2), axis = {}; Object.defineProperty(axis, "logBase", {get: getter});
  expect(() => decode({axes: {primaryValue: axis}})).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(() => decode({seriesStyles: new Array(1)})).toThrow(TypeError);
  expect(() => decodeDocumentChart({axes: {primaryValue: {logBase: 2}}}, context, budget({maxMaterializedCells: 2}))).toThrow("Calculation limit");
});
