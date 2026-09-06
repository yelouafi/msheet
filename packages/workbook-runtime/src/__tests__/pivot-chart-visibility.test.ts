import { expect, it } from "vitest";
import { projectPivotChartVisibility as project } from "../features/pivot-chart-visibility";
import type { PivotChartData } from "../model/pivot-chart-read";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const point = (index: number, col: number | null) => ({index, value: null, numericValue: null, cell: col === null ? null : {sheetId: "s", row: index, col}});
const input: PivotChartData = {pivotId: "p", sheetId: "s", sourceRevision: 1, resultRevision: 1,
  categories: [{index: 0, key: "a", text: "A"}, {index: 1, key: "b", text: "B"}], series: [
    {sourceIndex: 0, semanticKey: "x", name: "X", points: [point(0, 0), point(1, 0)]},
    {sourceIndex: 1, semanticKey: "y", name: "Y", points: [point(0, null), point(1, 1)]},
  ]};
const queries = {isRowFiltered: () => false, isRowHidden: () => false, isColumnHidden: (_: string, col: number) => col === 0};

it("drops a hidden series before category intersection and retains absent slots", () => {
  const result = project(input, {includeHiddenColumns: false}, queries, budget())!;
  expect(result.series.map(s => s.sourceIndex)).toEqual([1]);
  expect(result.categories.map(c => c.index)).toEqual([0, 1]);
  expect(result.series[0].points[0].cell).toBeNull();
  expect(Object.isFrozen(result.series[0].points)).toBe(true);
});

it("intersects partial hidden categories and bypasses excluded queries by default", () => {
  const rows = {...queries, isRowHidden: (_: string, row: number) => row === 0};
  expect(project(input, {includeHiddenRows: false}, rows, budget())!.categories.map(c => c.index)).toEqual([1]);
  const fail = () => {throw new Error("Should not query");};
  expect(project(input, {}, {isRowFiltered: fail, isRowHidden: fail, isColumnHidden: fail}, budget())).toEqual(input);
});

it("rejects invalid positional alignment and shares resource accounting", () => {
  expect(() => project({...input, series: [{...input.series[0], points: [point(2, 0)]}]}, {}, queries, budget())).toThrow("alignment");
  expect(() => project(input, {}, queries, budget({maxCellReads: 1}))).toThrow("Calculation limit");
});
