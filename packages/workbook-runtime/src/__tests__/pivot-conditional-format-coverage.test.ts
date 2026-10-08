import { expect, it } from "vitest";
import { preparePivotConditionalFormatCoverage } from "../features/pivot-conditional-format-coverage";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const scope = {kind: "pivotTableValues" as const, pivotTableId: "p", measureId: "m"};
const cell = (row: number, col: number, measureId = "m") => ({offset: {row, col}, coordinates: {measureId}});
const owner = () => ({id: "p", sheetId: "s", anchor: {row: 3, col: 4}, measureIds: ["m", "other"],
  cells: [cell(3, 2), cell(1, 1), cell(0, 1), cell(1, 1), cell(3, 1), cell(2, 1, "other")]});
const grid = {rows: 20, cols: 20};
const budget = () => createCalculationBudget(resolveCalculationLimits());

it("groups semantic measure cells into deterministic contiguous column runs", () => {
  const input = owner();
  const result = preparePivotConditionalFormatCoverage(scope, "s", input, grid, budget());
  expect(result).toEqual([
    {start: {row: 3, col: 5}, end: {row: 4, col: 5}},
    {start: {row: 6, col: 5}, end: {row: 6, col: 5}},
    {start: {row: 6, col: 6}, end: {row: 6, col: 6}},
  ]);
  input.anchor.row = 9; input.cells[0].offset.col = 9;
  expect(result[0].start).toEqual({row: 3, col: 5});
  expect(Object.isFrozen(result[0].start)).toBe(true);
});

it("retains empty coverage for an existing measure without current result cells", () => {
  expect(preparePivotConditionalFormatCoverage(scope, "s", {...owner(), cells: []}, grid, budget())).toEqual([]);
});

it.each([undefined, {...owner(), id: "foreign"}, {...owner(), sheetId: "other"}, {...owner(), measureIds: []}])(
  "rejects missing or mismatched scope ownership", input => {
    expect(() => preparePivotConditionalFormatCoverage(scope, "s", input, grid, budget())).toThrow(TypeError);
  },
);

it.each([cell(-1, 0), cell(20, 0), cell(0.5, 0)])("rejects invalid projected coordinates %j", invalid => {
  expect(() => preparePivotConditionalFormatCoverage(scope, "s", {...owner(), cells: [invalid]}, grid, budget())).toThrow(TypeError);
});

it("fails within the shared budget before returning partial coverage", () => {
  expect(() => preparePivotConditionalFormatCoverage(scope, "s", owner(), grid,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("maxMaterializedCells");
});
