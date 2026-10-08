import {expect, it} from "vitest";
import type {DataValidationRule} from "@msheet/core/types";
import {cloneDataValidationRule, normalizeDataValidationRule, rewriteDataValidationConditionFormulas} from "../index";

it("preserves legacy formula-rule cloning and exhaustive operand rewriting", () => {
  const numericRule: DataValidationRule = {
    id: "numeric", ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}],
    condition: {kind: "number", mode: "decimal", operator: "between",
      operand: {kind: "formula", formula: "=A1"}, operand2: {kind: "formula", formula: "=B1"}, formulaAnchor: {row: 0, col: 0}},
    invalidBehavior: "reject", allowBlank: false,
  };
  const clone = cloneDataValidationRule(numericRule);
  expect(clone).toEqual(numericRule);
  expect(clone.condition).not.toBe(numericRule.condition);
  if (clone.condition.kind !== "number" || numericRule.condition.kind !== "number") throw new Error("Expected numeric condition");
  expect(clone.condition.operand).not.toBe(numericRule.condition.operand);
  expect(clone.condition.formulaAnchor).not.toBe(numericRule.condition.formulaAnchor);
  expect(rewriteDataValidationConditionFormulas(numericRule.condition, formula => `${formula}+1`))
    .toMatchObject({operand: {formula: "=A1+1"}, operand2: {formula: "=B1+1"}});
  expect(rewriteDataValidationConditionFormulas({kind: "customFormula", formula: "=C1>0", formulaAnchor: {row: 0, col: 0}}, formula => `${formula}+1`))
    .toMatchObject({formula: "=C1>0+1"});
});

it("migrates legacy numeric operands into durable literal operands", () => {
  expect(normalizeDataValidationRule({ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
    condition: {kind: "number", mode: "decimal", operator: "between", operand: 1, operand2: 2}}))
    .toMatchObject({condition: {operand: {kind: "literal", value: 1}, operand2: {kind: "literal", value: 2}}});
});
