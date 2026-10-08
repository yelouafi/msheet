import { expect, it, vi } from "vitest";
import { decodeDocumentChartStyle, decodeDocumentChartSeriesStyle, decodeDocumentChartTextStyle } from "../features/document-chart-style";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));

it("preserves nested chart styles, fractional sizes, explicit false and palette order", () => {
  const input = {chartArea: {fill: {color: "#112233", transparency: 0}, line: {width: 0.5, dash: "dashDot", transparency: 1}},
    plotArea: {}, palette: ["#ff0000", "#00ff00", "#ff0000"]};
  const decoded = decodeDocumentChartStyle(input, budget());
  expect(decoded).toEqual(input);
  input.palette[0] = "#000000"; input.chartArea.line.width = 9;
  expect(decoded.palette?.[0]).toBe("#ff0000"); expect(decoded.chartArea?.line?.width).toBe(0.5);
  expect(Object.isFrozen(decoded.palette)).toBe(true);
  const text = {bold: false, italic: true, fontSize: 10.5, fontFamily: " My font ", color: "#123456"};
  expect(decodeDocumentChartTextStyle(text, budget())).toEqual(text);
  expect(decodeDocumentChartTextStyle({}, budget())).toEqual({});
});

it("supports every marker shape and line dash without adding defaults", () => {
  for (const shape of ["automatic", "circle", "dash", "diamond", "dot", "none", "plus", "square", "star", "triangle", "x"]) {
    expect(decodeDocumentChartSeriesStyle({marker: {shape, size: 3.5}}, budget())).toEqual({marker: {shape, size: 3.5}});
  }
  for (const dash of ["solid", "dash", "dot", "dashDot", "longDash"]) {
    expect(decodeDocumentChartSeriesStyle({line: {dash}}, budget())).toEqual({line: {dash}});
  }
});

it("rejects unsupported fields, invalid sizes, ratios and nested variants", () => {
  for (const input of [{fill: {transparency: -1}}, {fill: {transparency: 1.01}}, {fill: {color: "invalid"}},
    {line: {width: 0}}, {line: {width: Infinity}}, {line: {dash: "wavy"}},
    {marker: {size: -1}}, {marker: {shape: "hexagon"}}, {marker: {line: {extra: true}}}, {color: null}, {extra: true}]) {
    expect(() => decodeDocumentChartSeriesStyle(input, budget())).toThrow(TypeError);
  }
  for (const input of [{bold: 1}, {fontSize: 0}, {fontFamily: []}]) expect(() => decodeDocumentChartTextStyle(input, budget())).toThrow(TypeError);
});

it("rejects accessors, sparse palettes and exhausted nested allocation budgets", () => {
  const getter = vi.fn(() => "#000000"), fill = {}; Object.defineProperty(fill, "color", {get: getter});
  expect(() => decodeDocumentChartSeriesStyle({marker: {fill}}, budget())).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentChartStyle({palette: new Array(2)}, budget())).toThrow(TypeError);
  expect(() => decodeDocumentChartStyle({chartArea: {fill: {color: "#000000"}}}, budget({maxMaterializedCells: 2}))).toThrow("Calculation limit");
});
