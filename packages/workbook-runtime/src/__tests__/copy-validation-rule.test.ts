import {expect, it} from "vitest";
import {copyValidationRule, retainValidationRuleOutside} from "../features/copy-validation-rule";
import {createRuleFormulaBindingReader} from "../features/rule-formula-binding-reader";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {ownData} from "../internal/owned-data";
import type {AuthoredDataValidationRule} from "../model/workbook";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const source = {id: "s", name: "Source", rows: 20, cols: 20}, target = {...source, id: "t", name: "Target"};
const range = {start: {row: 2, col: 2}, end: {row: 5, col: 3}}, bounds = {topLeft: {row: 3, col: 2}, bottomRight: {row: 4, col: 3}};
function rule(): AuthoredDataValidationRule {return {id: "original", ranges: [range], allowBlank: true, invalidBehavior: "reject",
  inputMessage: {title: "Input", message: "Choose carefully"}, condition: {kind: "number", mode: "decimal", operator: "greaterThan", operand: {kind: "formula", formula: "=A1+$B$1"}}};}
it("copies numeric formula rules with a destination anchor and retained cross-sheet programs", () => {
  const input = rule(); input.ranges.push({...range});
  const original = ownData(input), copied = copyValidationRule(original, "copy", source, target, bounds, {row: 10, col: 8}, budget())!;
  expect(copied.ranges).toEqual([{start: {row: 10, col: 8}, end: {row: 11, col: 9}}]);
  expect(copied.condition).toMatchObject({formulaAnchor: {row: 10, col: 8}});
  expect(copied.inputMessage).toEqual(original.inputMessage);
  const slot = copied.formulaBindings![0], reader = createRuleFormulaBindingReader([{sheetId: target.id, ruleId: copied.id, ...slot}], budget());
  expect(reader.resolve({sheetId: target.id, ruleId: copied.id, formula: slot.formula, cell: {row: 10, col: 8}})).toBe("=G9+$B$1");
  expect(reader.resolve({sheetId: target.id, ruleId: copied.id, formula: slot.formula, cell: {row: 11, col: 9}})).toBe("=H10+$B$1");
  expect(original.formulaBindings).toBeUndefined();
});
it("preserves list source identity and checkbox presentation while clipping rule coverage", () => {
  const original = ownData({...rule(), condition: {kind: "list" as const, source: {kind: "reference" as const, formula: "=Source!$C$3:$D$6"}, formulaAnchor: {row: 2, col: 2}}});
  expect(copyValidationRule(original, "copy", source, target, bounds, {row: 0, col: 0}, budget())!.condition).toEqual({...original.condition, formulaAnchor: {row: 0, col: 0}});
  const checkbox = {...rule(), condition: {kind: "boolean" as const}, presentation: {kind: "checkbox" as const}};
  expect(copyValidationRule(checkbox, "check", source, target, bounds, {row: 0, col: 0}, budget())).toMatchObject({presentation: {kind: "checkbox"}, condition: {kind: "boolean"}});
});
it("retains the original implicit basis when overwriting the first covered rows", () => {
  const original = ownData(rule());
  const remaining = retainValidationRuleOutside(original, source, {topLeft: {row: 2, col: 2}, bottomRight: {row: 3, col: 3}}, budget())!;
  expect(remaining.ranges).toEqual([{start: {row: 4, col: 2}, end: {row: 5, col: 3}}]);
  expect(remaining.condition).toMatchObject({formulaAnchor: {row: 2, col: 2}});
  expect(retainValidationRuleOutside(original, source, {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 1}}, budget())).toBe(original);
  expect(retainValidationRuleOutside(original, source, {topLeft: range.start, bottomRight: range.end}, budget())).toBeNull();
});

it("copies an already bound rule again and restricts retained program coverage", () => {
  const first = copyValidationRule(rule(), "first", source, target, bounds, {row: 10, col: 8}, budget())!;
  const second = copyValidationRule(first, "second", target, target,
    {topLeft: {row: 10, col: 8}, bottomRight: {row: 11, col: 9}}, {row: 12, col: 10}, budget())!;
  const retained = retainValidationRuleOutside(second, target,
    {topLeft: {row: 12, col: 10}, bottomRight: {row: 12, col: 11}}, budget())!;
  const slot = retained.formulaBindings![0], reader = createRuleFormulaBindingReader([{sheetId: target.id, ruleId: retained.id, ...slot}], budget());
  expect(reader.resolve({sheetId: target.id, ruleId: retained.id, formula: slot.formula, cell: {row: 13, col: 11}})).toBe("=J12+$B$1");
  expect(() => reader.resolve({sheetId: target.id, ruleId: retained.id, formula: slot.formula, cell: {row: 12, col: 10}})).toThrow("Missing");
});
