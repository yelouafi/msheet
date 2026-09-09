import {expect, it} from "vitest";
import {createFormulaFunctionRegistry} from "@msheet/formula-language";
import {createRuleFormulaSlots} from "../features/create-rule-formula-slots";
import {createMoveFormulaNameScope} from "../features/move-formula-name-scope";
import {preflightMoveRuleOwner, RangeMoveRuleError} from "../features/preflight-move-rule-owner";
import {readStructuralFormulaBinding} from "../features/structural-formula-bindings";
import {createCalculationBudget, resolveCalculationLimits, CalculationLimitError} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const source = {id: "s", name: "Source", rows: 12, cols: 12}, reference = {id: "r", name: "Reference"};
const range = {start: {row: 3, col: 3}, end: {row: 3, col: 5}};
const registry = createFormulaFunctionRegistry([], {includeDefaultPacks: false});
const move = {bounds: {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 1}}, start: {row: 3, col: 3},
  nameScope: createMoveFormulaNameScope([], [source, reference], source.id, source.id, null, budget())};
const owner = {kind: "conditionalFormat" as const, sheetId: source.id, id: "cf"};
const slots = () => createRuleFormulaSlots(["=SUM(A1:C2)>0"], [range], range.start, source, budget())!;
it("reports the original rule identity when its full coverage has a partial reference", () => {
  try {
    preflightMoveRuleOwner(owner, slots(), {kind: "retained", ranges: [range], host: source}, move, budget(), registry);
    throw Error("Expected a rule reference failure");
  } catch (error) {
    expect(error).toBeInstanceOf(RangeMoveRuleError);
    expect(error).toMatchObject({owner}); expect(Object.isFrozen((error as RangeMoveRuleError).owner)).toBe(true);
  }
});
it("respects a retained reference host when checking an original rule", () => {
  const captured = slots().map(slot => ({...slot, bindings: slot.bindings.map(binding => ({...binding,
    basis: {...binding.basis, referenceHost: reference}}))}));
  expect(() => preflightMoveRuleOwner(owner, captured, {kind: "retained", ranges: [range], host: source}, move, budget(), registry)).not.toThrow();
});
it("replays earlier reference deletion instead of guarding stale authored text", () => {
  const current = {start: {row: 1, col: 3}, end: {row: 1, col: 5}};
  const captured = slots().map(slot => ({...slot, bindings: slot.bindings.map(binding => ({...binding, range: current,
    transforms: [{kind: "structural" as const, axis: "row" as const, target: {id: source.id, name: source.name}, sourceStart: 3, destinationStart: 1,
      splice: {kind: "delete" as const, size: 12, index: 0, count: 2}}]}))}));
  expect(readStructuralFormulaBinding(captured[0].bindings[0], current.start, budget(), registry)).toBe("=SUM(#REF!)>0");
  expect(() => preflightMoveRuleOwner(owner, captured, {kind: "retained", ranges: [current], host: source}, move, budget(), registry)).not.toThrow();
});
it("preserves calculation-limit failures without converting them into rule diagnostics", () => {
  expect(() => preflightMoveRuleOwner(owner, slots(), {kind: "retained", ranges: [range], host: source}, move,
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 1})), registry)).toThrow(CalculationLimitError);
});
