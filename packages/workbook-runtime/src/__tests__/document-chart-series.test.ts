import { expect, it, vi } from "vitest";
import { decodeDocumentChartSeries, documentChartTypes } from "../features/document-chart-series";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const sheets = {s: {gridRows: 10, gridCols: 10}};
const range = () => ({sheetId: "s", range: {start: {row: 1, col: 0}, end: {row: 3, col: 0}}});
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const decode = (input: unknown) => decodeDocumentChartSeries(input, sheets, budget());

it("preserves series order, repeated references and complete scatter/bubble metadata", () => {
  const input = [{name: " Series ", semanticKey: "member", sourceIndex: 0, axisGroup: "secondary", chartType: "bubble", color: "#123456",
    nameSource: {sheetId: "s", cell: {row: 0, col: 0}}, valuesSource: range(), xValuesSource: range(), bubbleSizeSource: range(),
    style: {marker: {shape: "circle", size: 3.5, fill: {transparency: 0.5}}}}, {}];
  const decoded = decode(input); expect(decoded).toEqual(input);
  input[0].valuesSource!.range.end.row = 8;
  expect(decoded[0].valuesSource?.range?.end.row).toBe(3);
  expect(Object.isFrozen(decoded[0].style?.marker)).toBe(true);
  for (const chartType of documentChartTypes) expect(decode([{chartType}])).toEqual([{chartType}]);
});

it("rejects invalid series metadata and out-of-grid references", () => {
  for (const value of [{axisGroup: "tertiary"}, {chartType: "radar"}, {sourceIndex: -1}, {sourceIndex: 0.5}, {color: "invalid"},
    {name: false}, {semanticKey: null}, {valuesSource: {...range(), sheetId: "missing"}},
    {nameSource: {sheetId: "s", cell: {row: 10, col: 0}}}, {style: {marker: {size: 0}}}, {extra: true}]) {
    expect(() => decode([value])).toThrow(TypeError);
  }
});

it("rejects sparse series, nested getters and shared-budget exhaustion", () => {
  expect(() => decode(new Array(1))).toThrow(TypeError);
  const getter = vi.fn(() => 1), cell = {col: 0}; Object.defineProperty(cell, "row", {get: getter});
  expect(() => decode([{nameSource: {sheetId: "s", cell}}])).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentChartSeries([{style: {marker: {size: 3}}}], sheets, budget({maxMaterializedCells: 2}))).toThrow("Calculation limit");
});
