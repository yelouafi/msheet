import { expect, it } from "vitest";
import { assembleIndexedChartSeries as assemble } from "../features/assemble-indexed-chart-series";
import type { ChartMatrixReadModel } from "../features/assemble-chart-matrix";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const point = (index: number, numericValue: number, sheetId = "y") => ({index, numericValue, sheetId, row: index + 1, col: 1, cell: null});
const label = (text: string) => ({text, fallback: text, source: null});
const source: ChartMatrixReadModel = {orientation: "columns", hasCategoryLabels: true, hasSeriesLabels: true,
  categories: [{...label("A"), index: 0}, {...label("C"), index: 2}], series: [{sourceIndex: 2, name: "Third", label: label("Third"), values: [point(0, 10), point(2, 30)]}]};
const reference = {sheetId: "fallback", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}};

it("selects stable source identity after earlier series are hidden", () => {
  const result = assemble(source, {sourceIndex: 2, valuesSource: reference}, 0, "line", {}, undefined, budget())!;
  expect(result).toMatchObject({sourceIndex: 2, presentationIndex: 0, name: "Third"});
  expect(result.points.map(p => [p.index, p.y.numericValue])).toEqual([[0, 10], [2, 30]]);
  expect(assemble(source, {sourceIndex: 0, valuesSource: reference}, 0, "line", {}, undefined, budget())).toBeNull();
  expect(assemble(null, {sourceIndex: 2, valuesSource: reference}, 0, "line", {}, undefined, budget())).toBeNull();
});

it("preserves presentation overrides and semantic keys independently of source identity", () => {
  const result = assemble(source, {sourceIndex: 2, name: "", semanticKey: "stable-key", axisGroup: "secondary", chartType: "bar", color: "#123456"},
    4, "line", {}, "Cell label", budget())!;
  expect(result).toMatchObject({sourceIndex: 2, presentationIndex: 4, name: "", semanticKey: "stable-key", axisGroup: "secondary", chartType: "bar", color: "#123456"});
  expect(assemble(source, {sourceIndex: 2}, 0, "line", {}, "Cell label", budget())!.name).toBe("Cell label");
  expect(Object.isFrozen(result.points[0].y)).toBe(true);
});

it("joins preprojected auxiliary vectors by original position", () => {
  const result = assemble(source, {sourceIndex: 2, xValuesSource: reference, bubbleSizeSource: reference}, 0, "bubble",
    {xValues: [point(1, 2, "x"), point(2, 3, "x")], bubbleSizes: [point(2, 40, "size")]}, undefined, budget())!;
  expect(result.points.map(p => [p.index, p.y.numericValue, p.x?.numericValue, p.bubbleSize?.numericValue])).toEqual([[2, 30, 3, 40]]);
});

it("rejects ambiguous source identity and accounts for lookup plus assembly", () => {
  expect(() => assemble({...source, series: [...source.series, ...source.series]}, {sourceIndex: 2}, 0, "line", {}, undefined, budget())).toThrow("Duplicate");
  expect(() => assemble(source, {sourceIndex: -1}, 0, "line", {}, undefined, budget())).toThrow("Invalid");
  expect(() => assemble(source, {sourceIndex: 2}, 0, "line", {}, undefined, budget({maxCellReads: 2}))).toThrow("Calculation limit");
  expect(() => assemble(source, {sourceIndex: 2, xValuesSource: reference}, 0, "scatter", {}, undefined, budget())).toThrow("Missing");
});
