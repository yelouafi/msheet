import { expect, it } from "vitest";
import type { CellRange, ConditionalFormatRule } from "@msheet/core/types";
import { prepareConditionalFormatClear } from "../features/conditional-format-clear";
import { ownData } from "../internal/owned-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const rect = (r1: number, c1: number, r2 = r1, c2 = c1): CellRange => ({start: {row: r1, col: c1}, end: {row: r2, col: c2}});
const rule = ownData<ConditionalFormatRule>({id: "r", priority: 0, ranges: [rect(0, 0, 5, 5)], condition: {type: "formula", formula: "=A1>0"}, format: {bold: true}});
const budget = () => createCalculationBudget(resolveCalculationLimits());
const grid = {rows: 10, cols: 10};
const covers = (range: CellRange, row: number, col: number) => row >= Math.min(range.start.row, range.end.row) && row <= Math.max(range.start.row, range.end.row)
  && col >= Math.min(range.start.col, range.end.col) && col <= Math.max(range.start.col, range.end.col);

it("subtracts overlapping/reversed cuts with a cell-membership oracle", () => {
  for (let offset = 0; offset < 5; offset++) {
    const cuts = [rect(offset, 1, offset + 1, 3), rect(4, 4, 2, 2)];
    const result = prepareConditionalFormatClear([rule], cuts, grid, budget());
    expect(result).toHaveLength(1);
    expect(result[0].id).toBe("r"); expect(result[0].formulaAnchor).toEqual({row: 0, col: 0});
    for (let row = 0; row < 6; row++) for (let col = 0; col < 6; col++) {
      const count = result[0].ranges.filter(range => covers(range, row, col)).length;
      expect(count).toBe(cuts.some(cut => covers(cut, row, col)) ? 0 : 1);
    }
  }
});

it("preserves no-op identity and removes completely covered rules", () => {
  const rules = ownData([rule]);
  expect(prepareConditionalFormatClear(rules, [rect(8, 8)], grid, budget())).toBe(rules);
  expect(prepareConditionalFormatClear(rules, [rect(0, 0, 5, 5)], grid, budget())).toEqual([]);
});

it("removes an intersected semantic scope as a whole", () => {
  const scoped = ownData({...rule, scope: {kind: "pivotTableValues" as const, pivotTableId: "p", measureId: "m"}});
  expect(prepareConditionalFormatClear([scoped], [rect(2, 2)], grid, budget())).toEqual([]);
});

it("rejects invalid bounds and fragmentation budget exhaustion", () => {
  expect(() => prepareConditionalFormatClear([rule], [rect(-1, 0)], grid, budget())).toThrow(TypeError);
  expect(() => prepareConditionalFormatClear([rule], [rect(1, 1, 4, 4)], grid,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 4})))).toThrow("maxMaterializedCells");
});
