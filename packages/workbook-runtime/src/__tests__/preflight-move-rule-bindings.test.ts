import {expect, it} from "vitest";
import {createFormulaFunctionRegistry} from "@msheet/formula-language";
import {preflightMoveRuleBindings} from "../features/preflight-move-rule-bindings";
import {createMoveFormulaNameScope} from "../features/move-formula-name-scope";
import {readStructuralFormulaBinding} from "../features/structural-formula-bindings";
import {ownData} from "../internal/owned-data";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const registry = createFormulaFunctionRegistry([], {includeDefaultPacks: false});
const host = {id: "a", name: "Source"};
function slots(formula: string, endRow = 9, endCol = 0) {
  return ownData([{formula, bindings: [{range: {start: {row: 0, col: 0}, end: {row: endRow, col: endCol}},
    basis: {formula, anchor: {row: 0, col: 0}, host, target: host}, transforms: [{kind: "move" as const,
      sourceRange: {start: {row: 4, col: 0}, end: {row: 5, col: 0}}, targetStart: {row: 0, col: 1}, relocate: false,
      nameScope: createMoveFormulaNameScope([], [host], "a", "a", null, budget())}]}]}]);
}
it("finds a partial intersection in an interior instance even when both endpoints are safe", () => {
  const original = slots("=SUM(A1:A2)");
  const binding = original[0].bindings[0];
  expect(() => readStructuralFormulaBinding(binding, binding.range.start, budget(), registry)).not.toThrow();
  expect(() => readStructuralFormulaBinding(binding, binding.range.end, budget(), registry)).not.toThrow();
  expect(() => preflightMoveRuleBindings(original, registry, budget())).toThrow(/partially intersects/);
  expect(original[0].bindings[0]).toBe(binding);
});
it("checks the complete row/column region grid for eligible moves", () => {
  expect(preflightMoveRuleBindings(slots("=A1", 5, 4), registry, budget())).toEqual({checkedInstances: 12});
  const table = slots("=Table1[Amount]", 2, 2);
  const ineligible = table.map(slot => ({...slot, bindings: slot.bindings.map(b => ({...b, transforms: [...b.transforms, ...b.transforms]}))}));
  expect(preflightMoveRuleBindings(ineligible, registry, budget())).toEqual({checkedInstances: 9});
});
it("proves constant-text programs over a million rows without enumerating them", () => {
  const original = slots("=$A$5+$Z$99", 999_999, 99);
  expect(preflightMoveRuleBindings(original, registry,
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 20, maxMaterializedCells: 100, maxDependencyEdges: 100}))))
    .toEqual({checkedInstances: 2});
  expect(() => preflightMoveRuleBindings(slots("=SUM($A$4:$A$5)", 999_999), registry, budget())).toThrow(/partially intersects/);
});
it("rejects variable scans beyond the budget and malformed programs without changing inputs", () => {
  const eligible = slots("=A1", 999_999, 99);
  const original = eligible.map(slot => ({...slot, bindings: slot.bindings.map(b => ({...b, transforms: [...b.transforms, ...b.transforms]}))}));
  const before = JSON.stringify(original);
  expect(() => preflightMoveRuleBindings(original, registry,
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 100})))).toThrow(/maxCellReads/);
  expect(JSON.stringify(original)).toBe(before);
  const invalid = [{...original[0], bindings: [{...original[0].bindings[0], range: {start: {row: 5, col: 0}, end: {row: 1, col: 0}}}]}];
  expect(() => preflightMoveRuleBindings(invalid, registry, budget())).toThrow(/coverage/);
});
