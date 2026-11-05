import {expect, it} from "vitest";
import {normalizeDataValidationRule, normalizeDataValidationRules, cloneDataValidationRule,
  resolveDataValidationSource, validateDataValidationInput, rewriteDataValidationConditionFormulas} from "../index";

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
it("rejects invalid literal operands and retains numeric validation semantics", () => {
  const condition = {kind: "number" as const, mode: "wholeNumber" as const, operator: "between" as const, operand: 1, operand2: 3};
  const rule = normalizeDataValidationRule({ranges, allowBlank: false, condition})!;
  expect(normalizeDataValidationRule({ranges, condition: {...condition, operand: NaN}})).toBeNull();
  for (const [input, valid] of [["2", true], ["2.5", false], ["4", false], ["", false]] as const)
    expect(validateDataValidationInput(rule, input).valid).toBe(valid);
});
it("normalizes and rewrites both formula operands without mutating the rule", () => {
  const rule = normalizeDataValidationRule({ranges, condition: {kind: "number", mode: "decimal", operator: "between",
    operand: {kind: "formula", formula: "=A1"}, operand2: {kind: "formula", formula: "=B1"}}})!;
  expect(rule.condition).toMatchObject({formulaAnchor: {row: 1, col: 0}});
  expect(rewriteDataValidationConditionFormulas(rule.condition, formula => formula + "+1"))
    .toMatchObject({operand: {formula: "=A1+1"}, operand2: {formula: "=B1+1"}});
  expect(rule.condition).toMatchObject({operand: {formula: "=A1"}, operand2: {formula: "=B1"}});
});
it("reports a missing named list source through the independent resolver", () => {
  const result = resolveDataValidationSource({kind: "namedRange", name: "Missing"},
    {hasSheet: () => true, getCellData: () => undefined, getNamedRange: () => undefined});
  expect(result).toMatchObject({values: [], error: {code: "missingNamedRange"}});
});

it("L2b1 leaves DV typed input grouping strict",()=>{
 const rule=normalizeDataValidationRule({ranges,allowBlank:false,condition:{kind:"number",mode:"decimal",operator:"between",operand:1,operand2:20000}})!;
 const context={locale:"fr-FR",decimalSeparator:",",thousandsSeparator:"."};
 expect(validateDataValidationInput(rule,"1.2345",undefined,context).valid).toBe(false);
 expect(validateDataValidationInput(rule,"1.234",undefined,context).valid).toBe(true);
 expect(rule.ranges).toHaveLength(1);
});
