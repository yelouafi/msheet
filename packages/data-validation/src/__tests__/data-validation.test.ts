import {expect, it} from "vitest";
import {normalizeDataValidationRule, normalizeDataValidationRules, cloneDataValidationRule} from "../index";

const ranges = [{start: {row: 3, col: 2}, end: {row: 1, col: 0}}];
it("normalizes legacy list input into an owned canonical rule", () => {
  const values = ["East", "east", "", "West"];
  const rule = normalizeDataValidationRule({ranges, condition: {kind: "list", values}})!;
  expect(rule).toMatchObject({id: "dv-1", allowBlank: true, invalidBehavior: "reject",
    ranges: [{start: {row: 1, col: 0}, end: {row: 3, col: 2}}],
    condition: {kind: "list", source: {kind: "literal", values: ["East", "West"]}}});
  values.push("North");
  expect(normalizeDataValidationRules([rule])).toEqual([rule]);
  expect(rule.condition).toMatchObject({source: {values: ["East", "West"]}});
  const clone = cloneDataValidationRule(rule); clone.ranges[0].start.row = 8;
  expect(rule.ranges[0].start.row).toBe(1);
});
it("normalizes both formula operands and their implicit anchor", () => {
  const rule = normalizeDataValidationRule({ranges, condition: {kind: "number", mode: "decimal", operator: "between",
    operand: {kind: "formula", formula: "=A1"}, operand2: {kind: "formula", formula: "=B1"}}})!;
  expect(rule.condition).toMatchObject({formulaAnchor: {row: 1, col: 0}});
  expect(rule.condition).toMatchObject({operand: {formula: "=A1"}, operand2: {formula: "=B1"}});
});
it("rejects invalid literal operands", () => {
  expect(normalizeDataValidationRule({ranges, condition: {kind: "number", mode: "wholeNumber", operator: "between", operand: NaN, operand2: 3}})).toBeNull();
});
