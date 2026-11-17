import { expect, it } from "vitest";
import { translateFormulaReferences } from "@msheet/formula-language";
import type { DataValidationRule } from "@msheet/core/types";
import { prepareRowValidationPermutation } from "../features/row-validation-permutation";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { ownData } from "../internal/owned-data";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const bounds = {topLeft: {row: 1, col: 1}, bottomRight: {row: 3, col: 2}};
const range = (top: number, left: number, bottom = top, right = left) => ({start: {row: top, col: left}, end: {row: bottom, col: right}});
const rule = (condition: DataValidationRule["condition"], ranges = [range(1, 1, 3, 2)]): DataValidationRule => ({
  id: "dv", ranges, condition, invalidBehavior: "reject", allowBlank: true,
});

it("preserves formula meaning when upward movement would corrupt a rebased formula", () => {
  const current = ownData([rule({kind: "customFormula", formula: "=B2>$A$1", formulaAnchor: {row: 1, col: 1}}, [range(3, 1, 3, 2)])]);
  const moved = prepareRowValidationPermutation(current, bounds, [3, 2, 1], budget());
  expect(moved).toHaveLength(1);
  expect(moved[0].id).toBe("dv");
  expect(moved[0].ranges).toEqual([range(1, 1, 1, 2)]);
  expect(moved[0].condition).toBe(current[0].condition);
  const condition = moved[0].condition;
  if (condition.kind !== "customFormula") throw new Error("Expected formula");
  expect(translateFormulaReferences(condition.formula, 1 - condition.formulaAnchor.row, 1 - condition.formulaAnchor.col)).toBe("=B2>$A$1");
  expect(translateFormulaReferences(condition.formula, 1 - condition.formulaAnchor.row, 2 - condition.formulaAnchor.col)).toBe("=C2>$A$1");
  expect(prepareRowValidationPermutation(moved, bounds, [3, 2, 1], budget())).toEqual(current);
  expect(Object.isFrozen(moved[0].ranges)).toBe(true);
});

it("retains outside coverage and maps overlapping ranges to their exact destination union", () => {
  const current = ownData([rule({kind: "boolean"}, [range(0, 0, 2, 1), range(1, 1, 2, 3)])]);
  const moved = prepareRowValidationPermutation(current, bounds, [3, 2, 1], budget());
  const covers = (ranges: typeof current[0]["ranges"], row: number, col: number) => ranges.some(r => row >= r.start.row && row <= r.end.row && col >= r.start.col && col <= r.end.col);
  for (let row = 0; row <= 4; row++) for (let col = 0; col <= 4; col++) {
    const sourceRow = row >= 1 && row <= 3 && col >= 1 && col <= 2 ? 4 - row : row;
    expect(covers(moved[0].ranges, row, col)).toBe(covers(current[0].ranges, sourceRow, col));
    expect(moved[0].ranges.filter(r => covers([r], row, col)).length).toBeLessThanOrEqual(1);
  }
  expect(moved[0].condition).toBe(current[0].condition);
});

it("makes an implicit numeric formula anchor explicit before coverage moves", () => {
  const current = ownData([rule({kind: "number", mode: "decimal", operator: "between", operand: {kind: "formula", formula: "=B4"}, operand2: {kind: "formula", formula: "=$C4"}}, [range(3, 1, 3, 2)])]);
  const moved = prepareRowValidationPermutation(current, bounds, [3, 2, 1], budget());
  expect(moved[0].condition).toEqual({...current[0].condition, formulaAnchor: {row: 3, col: 1}});
  const condition = moved[0].condition;
  if (condition.kind !== "number" || condition.operand.kind !== "formula" || condition.operand2?.kind !== "formula") throw new Error("Expected numeric formula");
  expect(translateFormulaReferences(condition.operand.formula, -2, 0)).toBe("=B2");
  expect(translateFormulaReferences(condition.operand2.formula, -2, 0)).toBe("=$C2");
  expect(current[0].condition).not.toHaveProperty("formulaAnchor");
});

it("keeps list sources fixed and scales independently of coverage width", () => {
  const source = {kind: "reference" as const, formula: "=Sheet2!$A$11:$A$21"};
  const current = ownData([rule({kind: "list", source, formulaAnchor: {row: 1, col: 0}}, [range(1, 0, 1, 100_000_000)])]);
  const wide = {topLeft: {row: 1, col: 0}, bottomRight: {row: 3, col: 100_000_000}};
  const moved = prepareRowValidationPermutation(current, wide, [3, 2, 1],
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 3, maxMaterializedCells: 10, maxDependencyEdges: 25})));
  expect(moved[0].ranges).toEqual([range(3, 0, 3, 100_000_000)]);
  expect(moved[0].condition).toBe(current[0].condition);
  expect(prepareRowValidationPermutation(moved, wide, [3, 2, 1], budget())).toEqual(current);
});

it("preserves source rules on malformed plans, late failures and identity permutations", () => {
  const current = ownData([rule({kind: "boolean"})]);
  expect(() => prepareRowValidationPermutation(current, bounds, [1, 1, 3], budget())).toThrow("bijection");
  expect(() => prepareRowValidationPermutation([...current, ...current], bounds, [3, 2, 1], budget())).toThrow("identity");
  expect(() => prepareRowValidationPermutation(current, bounds, [3, 2, 1],
    createCalculationBudget(resolveCalculationLimits({maxDependencyEdges: 1})))).toThrow("limit");
  expect(prepareRowValidationPermutation(current, bounds, [1, 2, 3], budget())).toBe(current);
  expect(prepareRowValidationPermutation(current, bounds, [3, 2, 1], budget())).toBe(current);
  expect(current).toEqual([rule({kind: "boolean"})]);
});

it("handles thousands of row displacements without reserving quadratic union work", () => {
  const current = ownData([rule({kind: "boolean"}, [range(0, 0, 1499, 0)])]);
  const body = {topLeft: {row: 0, col: 0}, bottomRight: {row: 1999, col: 0}};
  const moved = prepareRowValidationPermutation(current, body, Array.from({length: 2000}, (_, index) => 1999 - index),
    createCalculationBudget(resolveCalculationLimits({maxDependencyEdges: 100_000, maxMaterializedCells: 20_000, maxCellReads: 2000})));
  expect(moved[0].ranges).toEqual([range(500, 0, 1999, 0)]);
  expect(current[0].ranges).toEqual([range(0, 0, 1499, 0)]);
});
