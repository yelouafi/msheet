import { expect, it, vi } from "vitest";
import {ErrorType} from "@msheet/core/errors";
import type { DataValidationCondition, DataValidationRule } from "@msheet/core/types";
import { checkDataValidation, selectDataValidationRule, type ValidationQueries } from "../features/data-validation-check";
import { createCalculationBudget, resolveCalculationLimits, CalculationLimitError } from "../model/calculation-limits";
import type { CellContent } from "../model/workbook";
import type { StoredValue } from "../model/value";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const rule = (condition: DataValidationCondition): DataValidationRule => ({id: "rule-1", ranges: [{start: {row: 1, col: 0}, end: {row: 3, col: 0}}],
  allowBlank: true, invalidBehavior: "reject", condition, errorMessage: {title: "Check input", message: "Choose another value"}});
const queries: ValidationQueries = {resolveList: () => ({values: [], error: "unresolved"}), evaluateOperand: () => null, evaluateCustom: () => "error"};
function candidate(input: string, value: StoredValue = input, source: "text" | "number" | "formula" = "text") {
  const content: CellContent = source === "formula" ? {kind: "formula", formula: input} : {kind: "literal", input, value,
    source: source === "number" ? {kind: "number", fractionDigits: 0, isPercent: false} : {kind: "text"}};
  return {input, value, content};
}
const check = (condition: DataValidationCondition, cell = candidate(""), ports = queries) => checkDataValidation(rule(condition), cell, "en-US", ports, budget());

it("selects the last covering rule including reversed ranges without changing precedence", () => {
  const first = rule({kind: "boolean"}), second = {...first, id: "second", ranges: [{start: {row: 2, col: 1}, end: {row: 1, col: 0}}]};
  expect(selectDataValidationRule([first, second], {row: 1, col: 0}, budget())).toBe(second);
  expect(selectDataValidationRule([first, second], {row: 3, col: 0}, budget())).toBe(first);
  expect(selectDataValidationRule([first, second], {row: 4, col: 0}, budget())).toBeUndefined();
});

it("keeps boolean and list input rules distinct from calculated formula results", () => {
  expect(check({kind: "boolean"}, candidate(" TRUE ")).valid).toBe(true);
  expect(check({kind: "boolean"}, candidate("=TRUE()", true, "formula")).valid).toBe(false);
  expect(check({kind: "boolean"}, candidate(" ")).valid).toBe(false);
  const list = rule({kind: "list", source: {kind: "literal", values: ["I", "", "I"]}});
  expect(checkDataValidation(list, candidate("ı"), "tr-TR", queries, budget()).valid).toBe(true);
  expect(checkDataValidation(list, candidate("ı"), "en-US", queries, budget()).valid).toBe(false);
  expect(checkDataValidation({...list, allowBlank: false}, candidate(""), "en-US", queries, budget()).valid).toBe(false);
});

it("reports unresolved list sources separately while preserving allowed blanks and warning metadata", () => {
  const input = rule({kind: "list", source: {kind: "namedRange", name: "Choices"}}), ports: ValidationQueries = {
    ...queries, resolveList: () => ({values: [], error: "missingNamedRange"}),
  };
  expect(checkDataValidation(input, candidate(""), "en-US", ports, budget())).toEqual({valid: true, ruleId: "rule-1", sourceError: "missingNamedRange"});
  const decision = checkDataValidation({...input, invalidBehavior: "warn"}, candidate("A"), "en-US", ports, budget());
  expect(decision).toMatchObject({valid: false, behavior: "warn", sourceError: "missingNamedRange", message: input.errorMessage});
  input.errorMessage!.message = "Changed";
  expect(decision.message?.message).toBe("Choose another value"); expect(Object.isFrozen(decision)).toBe(true);
});

it("checks calculated numeric values, whole-number modes, reversed thresholds and operand errors", () => {
  const numeric: DataValidationCondition = {kind: "number", mode: "decimal", operator: "between", operand: {kind: "literal", value: 10}, operand2: {kind: "literal", value: 2}};
  expect(check(numeric, candidate("=2+3", {kind: "number", value: 5}, "formula")).valid).toBe(true);
  expect(check(numeric, candidate("5", "5")).valid).toBe(false);
  expect(check({...numeric, mode: "wholeNumber"}, candidate("5.5", {kind: "number", value: 5.5}, "number")).valid).toBe(false);
  expect(check({...numeric, operand: {kind: "formula", formula: "=A1"}}, candidate("5", {kind: "number", value: 5}, "number")).valid).toBe(false);
  expect(check({...numeric, operand: {kind: "formula", formula: "=A1"}}, candidate("5", {kind: "number", value: 5}, "number"), {...queries, evaluateOperand: () => 10}).valid).toBe(true);
  expect(check(numeric, candidate('=""', "", "formula")).valid).toBe(true);
});

it("counts Unicode code points and canonical calculated text without allocating a character array", () => {
  const text: DataValidationCondition = {kind: "number", mode: "textLength", operator: "equal", operand: {kind: "literal", value: 2}};
  expect(check(text, candidate('="🙂x"', "🙂x", "formula")).valid).toBe(true);
  expect(check({...text, operand: {kind: "literal", value: 4}}, candidate("TRUE", true)).valid).toBe(true);
  expect(check(text, candidate("12", {kind: "number", value: 12}, "number")).valid).toBe(true);
  expect(check({...text, operand: {kind: "formula", formula: "=A1"}}, candidate("ab"), {...queries, evaluateOperand: () => 2.5}).valid).toBe(false);
});

it("treats custom formula errors as disabled validation but propagates resource failures", () => {
  const custom: DataValidationCondition = {kind: "customFormula", formula: "=A1", formulaAnchor: {row: 0, col: 0}};
  expect(check(custom, candidate("A"), {...queries, evaluateCustom: () => false}).valid).toBe(false);
  expect(check(custom, candidate("A"), {...queries, evaluateCustom: () => "error"}).valid).toBe(true);
  const evaluateCustom = vi.fn(() => {throw new CalculationLimitError("maxExpressionSteps");});
  expect(() => check(custom, candidate("A"), {...queries, evaluateCustom})).toThrow("Calculation limit");
  expect(check(custom, candidate(""), {...queries, evaluateCustom}).valid).toBe(true);
  expect(evaluateCustom).toHaveBeenCalledTimes(1);
  expect(() => checkDataValidation(rule({kind: "boolean"}), candidate("TRUE"), "en-US", queries, budget({maxCellReads: 1}))).toThrow("Calculation limit");
});

it("accepts parsed localized boolean literals while excluding formula and quoted text results", () => {
  expect(check({kind: "boolean"}, candidate("VRAI", true)).valid).toBe(true);
  expect(check({kind: "boolean"}, candidate("FAUX", false)).valid).toBe(true);
  expect(check({kind: "boolean"}, candidate("=VRAI", true, "formula")).valid).toBe(false);
  expect(check({kind: "boolean"}, candidate("'VRAI", "VRAI")).valid).toBe(false);
});

it.each([
  {input: "0.5", value: {kind: "number" as const, value: 0.5}, valid: true},
  {input: "TRUE", value: true, valid: false},
  {input: "0.5", value: "0.5", valid: false},
  {input: "#DIV/0!", value: {kind: "error" as const, type: ErrorType.DIV0}, valid: false},
])("numeric validation judges source-less typed $input ($valid) without parsing raw input", ({input, value, valid}) => {
  const content: CellContent = {kind: "literal", input, value};
  expect(check({kind: "number", mode: "decimal", operator: "between", operand: {kind: "literal", value: 0}, operand2: {kind: "literal", value: 1}},
    {input, content, value}).valid).toBe(valid);
});
