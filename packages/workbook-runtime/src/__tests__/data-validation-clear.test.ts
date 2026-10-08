import { expect, it } from "vitest";
import { prepareDataValidationClear } from "../features/data-validation-clear";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { ownData } from "../internal/owned-data";
import type { AuthoredDataValidationRule } from "../model/workbook";
const rect = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const budget = () => createCalculationBudget(resolveCalculationLimits());
const rule = ownData<AuthoredDataValidationRule>({id: "r", ranges: [rect(0, 0, 5, 5)], condition: {kind: "number", mode: "decimal", operator: "lessThan", operand: {kind: "formula", formula: "=A1"}}, allowBlank: false, invalidBehavior: "reject"});
const covers = (range: ReturnType<typeof rect>, row: number, col: number) => row >= Math.min(range.start.row, range.end.row) && row <= Math.max(range.start.row, range.end.row)
  && col >= Math.min(range.start.col, range.end.col) && col <= Math.max(range.start.col, range.end.col);

it("subtracts overlapping cuts without rebasing implicit relative formulas", () => {
  for (let offset = 0; offset < 5; offset++) {
    const cuts = [rect(offset, 0, offset + 1, 3), rect(4, 4, 2, 2)];
    const result = prepareDataValidationClear([rule], cuts, budget());
    expect(result).toHaveLength(1);
    expect(result[0].condition).toMatchObject({formulaAnchor: {row: 0, col: 0}, operand: {formula: "=A1"}});
    for (let row = 0; row < 6; row++) for (let col = 0; col < 6; col++)
      expect(result[0].ranges.filter(range => covers(range, row, col))).toHaveLength(cuts.some(cut => covers(cut, row, col)) ? 0 : 1);
  }
  const rules = ownData([rule]);
  expect(prepareDataValidationClear(rules, [rect(8, 8)], budget())).toBe(rules);
  expect(prepareDataValidationClear(rules, [rect(0, 0, 5, 5)], budget())).toEqual([]);
  expect(() => prepareDataValidationClear(rules, [rect(1, 1, 4, 4)], createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 3})))).toThrow("maxMaterializedCells");
});
