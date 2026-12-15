import { expect, it } from "vitest";
import { collectRuleFormulas, decodeDocumentRuleFormulaSlots } from "../features/document-rule-formula-slots";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const range = {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, host = {id: "s", name: "Data"}, grid = {rows: 10, cols: 10};
const slot = (formula: string) => ({formula, bindings: [{range, basis: {formula, anchor: {row: 0, col: 0}, host, target: host}, transforms: []}]});

it("collects validation operands and conditional-format threshold formulas without duplicate slots", () => {
  expect(collectRuleFormulas({family: "validation", value: {kind: "number", mode: "decimal", operator: "between",
    operand: {kind: "formula", formula: "=A1"}, operand2: {kind: "formula", formula: "=A1"}}}, budget())).toEqual(["=A1"]);
  expect(collectRuleFormulas({family: "conditionalFormat", value: {type: "colorScale", minColor: "#000000", maxColor: "#ffffff",
    min: {type: "formula", value: {kind: "formula", formula: "=A1"}},
    max: {type: "formula", value: {kind: "formula", formula: "=B1"}}}}, budget())).toEqual(["=A1", "=B1"]);
  expect(collectRuleFormulas({family: "validation", value: {kind: "boolean"}}, budget())).toEqual([]);
});

it("decodes complete slots and rejects stale, missing, duplicate or incomplete programs", () => {
  const input = [slot("=B1"), slot("=A1")], expected = ["=A1", "=B1"];
  const decoded = decodeDocumentRuleFormulaSlots(input, expected, host.id, [range], grid, budget());
  expect(decoded).toEqual(input); expect(Object.isFrozen(decoded[0].bindings)).toBe(true);
  expect(() => decodeDocumentRuleFormulaSlots(input.slice(1), expected, host.id, [range], grid, budget())).toThrow("Missing");
  expect(() => decodeDocumentRuleFormulaSlots([...input, input[0]], expected, host.id, [range], grid, budget())).toThrow("duplicate");
  expect(() => decodeDocumentRuleFormulaSlots(input, ["=A1", "=C1"], host.id, [range], grid, budget())).toThrow("Unexpected");
  expect(() => decodeDocumentRuleFormulaSlots([{formula: "=A1", bindings: []}], ["=A1"], host.id, [range], grid, budget())).toThrow("coverage");
});

it("rejects accessor slots without invoking them", () => {
  let calls = 0;
  const input = [slot("=A1")]; Object.defineProperty(input, "0", {get() { calls++; return {}; }});
  expect(() => decodeDocumentRuleFormulaSlots(input, ["=A1"], host.id, [range], grid, budget())).toThrow("entry");
  expect(calls).toBe(0);
});

it("charges both operand texts before deduplication and preserves charge order on failure", () => {
  const condition = {kind: "number" as const, mode: "decimal" as const, operator: "between" as const,
    operand: {kind: "formula" as const, formula: "=A1"}, operand2: {kind: "formula" as const, formula: "=A1"}};
  const exact = createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 8, maxMaterializedCells: 1}));
  expect(collectRuleFormulas({family: "validation", value: condition}, exact)).toEqual(["=A1"]);
  expect(exact.remaining("maxExpressionSteps")).toBe(0);
  expect(exact.remaining("maxMaterializedCells")).toBe(0);
  const short = createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 7, maxMaterializedCells: 2}));
  expect(() => collectRuleFormulas({family: "validation", value: condition}, short)).toThrow("Calculation limit exceeded: maxExpressionSteps");
  expect(short.remaining("maxExpressionSteps")).toBe(3);
  expect(short.remaining("maxMaterializedCells")).toBe(1);
});
