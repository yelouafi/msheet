import { expect, it } from "vitest";
import { assembleExplicitChartSeries as assemble } from "../features/assemble-explicit-chart-series";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const point = (index: number, numericValue: number | null, sheetId = "y") => ({index, numericValue, sheetId, row: index + 5, col: 0, cell: null});
const reference = {sheetId: "s", range: {start: {row: 0, col: 0}, end: {row: 3, col: 0}}};

it("pairs filtered X/Y/size samples by original index rather than shortened-array offset", () => {
  const sources = {values: [point(0, 10), point(2, 30), point(3, null)],
    xValues: [point(0, 1, "x"), point(1, 2, "x"), point(3, 4, "x")], bubbleSizes: [point(3, 40, "size")]};
  const result = assemble({xValuesSource: reference, bubbleSizeSource: reference}, 0, "bubble", sources, undefined, budget());
  expect(result.points.map(p => [p.index, p.y.numericValue, p.x?.numericValue, p.bubbleSize?.numericValue])).toEqual([[0, 10, 1, undefined], [3, null, 4, 40]]);
  expect(result.points[1].x?.sheetId).toBe("x");
  expect(result.points[1].bubbleSize?.sheetId).toBe("size");
  sources.values[0].numericValue = 999;
  expect(result.points[0].y.numericValue).toBe(10);
  expect(Object.isFrozen(result.points[0].y)).toBe(true);
});

it("preserves presentation precedence and keeps unpaired categorical Y positions", () => {
  const values = [point(1, null), point(3, 7)];
  const result = assemble({name: "Explicit", axisGroup: "secondary", chartType: "line", color: "#123456", style: {color: "#abcdef"}},
    2, "column", {values}, "Cell name", budget());
  expect(result).toMatchObject({name: "Explicit", presentationIndex: 2, axisGroup: "secondary", chartType: "line", color: "#123456"});
  expect(result.points.map(p => p.index)).toEqual([1, 3]);
  expect(assemble({}, 2, "line", {values}, "Cell name", budget()).name).toBe("Cell name");
  expect(assemble({}, 2, "line", {values}, undefined, budget()).name).toBe("Series 3");
  expect(assemble({style: {fill: {color: "#abcdef"}}}, 0, "line", {values}, undefined, budget()).color).toBe("#abcdef");
});

it("rejects missing explicit reads, duplicate positions, and exhausted work budgets", () => {
  expect(() => assemble({xValuesSource: reference}, 0, "scatter", {values: [point(0, 1)]}, undefined, budget())).toThrow("Missing");
  expect(() => assemble({}, 0, "line", {values: [point(1, 1), point(1, 2)]}, undefined, budget())).toThrow("ordered and unique");
  expect(() => assemble({}, 0, "line", {values: [point(1, 1), point(0, 2)]}, undefined, budget())).toThrow("ordered and unique");
  expect(() => assemble({}, 0, "line", {values: [point(0, 1)]}, undefined, budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
});
