import { expect, it } from "vitest";
import { projectStructuralPivotFormulaInstance } from "../features/structural-pivot-formula-instance";
import { AxisSplice } from "../internal/axis-splice";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const report = {id: "report", name: "Report"}, data = {id: "data", name: "Data"};
const input = {formula: "=Data!B6+$Z$20", formulaAnchor: {row: 5, col: 1}, reportAnchor: {row: 4, col: 0},
  offset: {row: 2, col: 1}, host: report};
it("retains a generated caller even when its physical worksheet row is deleted", () => {
  const result = projectStructuralPivotFormulaInstance({...input, target: report}, "row", new AxisSplice("delete", 30, 6, 1), budget());
  expect(result).toEqual({cell: {row: 6, col: 1}, formula: "=Data!B7+$Z$19"});
});
it("moves callers with a deleted report origin and clamps only the origin", () => {
  const result = projectStructuralPivotFormulaInstance({...input, target: report}, "row", new AxisSplice("delete", 30, 3, 3), budget());
  expect(result).toEqual({cell: {row: 5, col: 1}, formula: "=Data!B7+$Z$17"});
});
it("rewrites external references independently of the report caller", () => {
  const result = projectStructuralPivotFormulaInstance({...input, target: data}, "row", new AxisSplice("delete", 30, 6, 1), budget());
  expect(result).toEqual({cell: {row: 6, col: 1}, formula: "=#REF!+$Z$20"});
});
it("rejects coordinate overflow before producing a candidate", () => {
  expect(() => projectStructuralPivotFormulaInstance({...input, target: data, offset: {row: Number.MAX_SAFE_INTEGER - 1, col: 0}},
    "row", new AxisSplice("insert", 30, 2, 1), budget())).toThrow("coordinate");
});
