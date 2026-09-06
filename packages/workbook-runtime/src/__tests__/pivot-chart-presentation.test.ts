import { expect, it } from "vitest";
import { applyPivotChartPresentation as apply } from "../features/pivot-chart-presentation";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const series = [{semanticKey: "pear", sourceIndex: 0, name: "Pears", points: [{value: 4}]}, {semanticKey: "apple", sourceIndex: 1, name: "Apples", points: [{value: 2}]}];

it("prefers semantic identity over positional overrides and preserves source order", () => {
  const result = apply(series, {series: [{sourceIndex: 0, color: "#ff0000"}, {semanticKey: "pear", sourceIndex: 8, name: "Saved", color: "#0000ff"}]}, budget());
  expect(result.map(s => [s.sourceIndex, s.semanticKey, s.name, s.presentationIndex, s.color])).toEqual([
    [0, "pear", "Saved", 1, "#0000ff"], [1, "apple", "Apples", undefined, undefined],
  ]);
  expect(result[0].points).toEqual([{value: 4}]);
  expect(Object.isFrozen(result[0].points[0])).toBe(true);
});

it("keeps first matches, explicit empty names, and the presentation style precedence", () => {
  const result = apply(series, {series: [{semanticKey: "pear", name: "", axisGroup: "secondary", chartType: "line", style: {fill: {color: "#123456"}}},
    {semanticKey: "pear", name: "Ignored"}], seriesStyles: [{color: "#ffffff"}, {line: {color: "#abcdef"}}]}, budget());
  expect(result[0]).toMatchObject({name: "", axisGroup: "secondary", chartType: "line", color: "#123456", presentationIndex: 0});
  expect(result[1].color).toBe("#abcdef");
});

it("does not treat range or name-driven specs as positional presentation", () => {
  const reference = {sheetId: "s", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}};
  for (const extra of [{valuesSource: reference}, {xValuesSource: reference}, {bubbleSizeSource: reference}, {nameSource: {sheetId: "s", cell: {row: 0, col: 0}}}]) {
    expect(apply(series, {series: [{sourceIndex: 0, name: "Wrong", ...extra}]}, budget())[0].name).toBe("Pears");
  }
  expect(() => apply(series, {series: [{semanticKey: "pear"}]}, budget({maxCellReads: 1}))).toThrow("Calculation limit");
});
