import { expect, it } from "vitest";
import { translateFormulaReferences } from "@msheet/formula-language";
import { AxisSplice } from "../internal/axis-splice";
import { projectStructuralFormulaInstance } from "../features/structural-formula-instance";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const host = {id: "s", name: "Sheet1"}, anchor = {row: 0, col: 0};
const project = (formula: string, row: number, splice: AxisSplice) => projectStructuralFormulaInstance({formula, anchor, cell: {row, col: 0}, host, target: host}, "row", splice, budget());

it("preserves distinct relative offsets when host cells and their targets cross different insertion boundaries", () => {
  const splice = new AxisSplice("insert", 20, 5, 1);
  const first = project("=A6", 0, splice)!, later = project("=A6", 10, splice)!;
  expect(first).toEqual({cell: {row: 0, col: 0}, formula: "=A7"});
  expect(later).toEqual({cell: {row: 11, col: 0}, formula: "=A17"});
  expect(translateFormulaReferences(first.formula, later.cell.row, 0)).toBe("=A18");
  expect(translateFormulaReferences(first.formula, later.cell.row, 0)).not.toBe(later.formula);
});

it("does not propagate an anchor instance's deleted reference to other surviving instances", () => {
  const splice = new AxisSplice("delete", 20, 5, 1);
  expect(project("=A6", 0, splice)?.formula).toBe("=#REF!");
  expect(project("=A6", 1, splice)).toEqual({cell: {row: 1, col: 0}, formula: "=A6"});
  expect(project("=A6", 5, splice)).toBeNull();
  expect(project("=A6", 6, new AxisSplice("delete", 20, 0, 1))).toEqual({cell: {row: 5, col: 0}, formula: "=A11"});
});

it("projects absolute and qualified references on external hosts without moving the host cell", () => {
  const result = projectStructuralFormulaInstance({formula: "=Sheet1!$A$6+Sheet1!A6+A6", anchor, cell: {row: 10, col: 0},
    host: {id: "other", name: "Other"}, target: host}, "row", new AxisSplice("insert", 20, 5, 1), budget());
  expect(result).toEqual({cell: {row: 10, col: 0}, formula: "=Sheet1!$A$7+Sheet1!A17+A16"});
});

it("handles column-relative instances and reserves work before formula translation", () => {
  const input = {formula: "=F1", anchor, cell: {row: 0, col: 10}, host, target: host};
  const splice = new AxisSplice("insert", 20, 5, 1);
  expect(projectStructuralFormulaInstance(input, "col", splice, budget())).toEqual({cell: {row: 0, col: 11}, formula: "=Q1"});
  expect(() => projectStructuralFormulaInstance(input, "col", splice, budget({maxExpressionSteps: 1}))).toThrow("Calculation limit");
  expect(input.formula).toBe("=F1");
});
