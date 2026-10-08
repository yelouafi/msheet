import {expect, it} from "vitest";
import {checkDataValidation} from "../features/data-validation-check";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import type {DataValidationRule} from "@msheet/core/types";

it("owns proposed list feedback values and budgets their materialization", () => {
  const values = ["Allowed", "Other"];
  const rule: DataValidationRule = {id: "rule-1", ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
    condition: {kind: "list", source: {kind: "namedRange", name: "Choices"}}, allowBlank: true, invalidBehavior: "warn"};
  const candidate = {input: "Invalid", content: {kind: "literal", input: "Invalid", value: "Invalid"}, value: "Invalid"} as const;
  const queries = {resolveList: () => ({values}), evaluateOperand: () => null, evaluateCustom: () => false};
  const budget = () => createCalculationBudget(resolveCalculationLimits({}));
  const decision = checkDataValidation(rule, candidate, "en-US", queries, budget());
  values[0] = "Changed";
  expect(decision.allowedValues).toEqual(["Allowed", "Other"]);
  expect(Object.isFrozen(decision.allowedValues)).toBe(true);
  expect(() => checkDataValidation(rule, candidate, "en-US", queries,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("Calculation limit");
  expect(checkDataValidation({...rule, invalidBehavior: "allow"}, candidate, "en-US", queries, budget())).not.toHaveProperty("allowedValues");
});
