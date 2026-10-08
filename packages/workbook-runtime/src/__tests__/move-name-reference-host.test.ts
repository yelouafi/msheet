import {expect, it} from "vitest";
import {createFormulaFunctionRegistry} from "@msheet/formula-language";
import {createRuleFormulaSlots} from "../features/create-rule-formula-slots";
import {moveRuleFormulaBindings} from "../features/move-rule-formula-bindings";
import {createMoveFormulaNameScope} from "../features/move-formula-name-scope";
import {readStructuralFormulaBinding, extendStructuralFormulaBindings} from "../features/structural-formula-bindings";
import {decodeDocumentFormulaBinding} from "../features/document-formula-binding";
import {decodeDocumentFormulaMove} from "../features/document-formula-move";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {AxisSplice} from "../internal/axis-splice";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const registry = createFormulaFunctionRegistry([], {includeDefaultPacks: false});
const source = {id: "s", name: "Source", rows: 30, cols: 30}, target = {...source, id: "t", name: "Target"}, reference = {id: "r", name: "Reference"};
const sourceRange = {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, targetStart = {row: 5, col: 2};
const ranges = [{start: targetStart, end: {row: 6, col: 2}}];
const nameScope = () => createMoveFormulaNameScope([{name: "Rate", scope: {kind: "worksheet", sheetId: "s"}}],
  [source, target, reference], "s", "t", null, budget());
function moved(preserveReferenceHost: boolean) {
  const initial = createRuleFormulaSlots(["=Source!A1+Z9+Rate"], [sourceRange], sourceRange.start, source, budget())!;
  const slots = initial.map(slot => ({...slot, bindings: slot.bindings.map(binding => ({...binding, basis: {...binding.basis, referenceHost: reference}}))}));
  return moveRuleFormulaBindings(slots, {kind: "moved", ranges, host: target, preserveReferenceHost},
    {bounds: {topLeft: sourceRange.start, bottomRight: sourceRange.end}, start: targetStart, nameScope: nameScope()}, budget(), registry)[0].bindings[0];
}

it("moves caller coordinates while preserving a third-sheet reference host and its lexical scope", () => {
  const binding = moved(true);
  expect(binding.basis.host.id).toBe("t"); expect(binding.basis.referenceHost).toEqual(reference);
  expect(readStructuralFormulaBinding(binding, targetStart, budget(), registry)).toBe("=Target!C6+Z9+Rate");
  expect(readStructuralFormulaBinding(binding, {row: 6, col: 2}, budget(), registry)).toBe("=Target!C7+Z10+Rate");
  expect(decodeDocumentFormulaBinding(JSON.parse(JSON.stringify(binding)), "t", target, budget())).toEqual(binding);
});

it("retains the original reference host through later structural edits and deletion checks", () => {
  const binding = moved(true);
  const extended = extendStructuralFormulaBindings([binding], reference, "row", new AxisSplice("insert", 30, 0, 1), budget());
  expect(readStructuralFormulaBinding(extended[0], targetStart, budget(), registry)).toBe("=Target!C6+Z10+Rate");
  const deleted = {...binding, transforms: [...binding.transforms, {kind: "deleteSheet" as const, sheetId: "r", sheetName: "Reference"}]};
  expect(() => decodeDocumentFormulaBinding(deleted, "t", target, budget())).toThrow(/deleted host/);
  expect(() => readStructuralFormulaBinding(deleted, targetStart, budget(), registry)).toThrow(/deleted host/);
  const sourceDeleted = {...binding, transforms: [...binding.transforms, {kind: "deleteSheet" as const, sheetId: "s", sheetName: "Source"}]};
  expect(decodeDocumentFormulaBinding(sourceDeleted, "t", target, budget())).toEqual(sourceDeleted);
  expect(readStructuralFormulaBinding(sourceDeleted, targetStart, budget(), registry)).toBe("=Target!C6+Z9+Rate");
});

it("keeps ordinary owner relocation behavior and validates the stored preservation mode", () => {
  const binding = moved(false);
  expect(readStructuralFormulaBinding(binding, targetStart, budget(), registry)).toBe("=C6+Reference!Z9+Source!Rate");
  const step = binding.transforms[0];
  expect(() => decodeDocumentFormulaMove({...step, preserveReferenceHost: "yes"}, budget())).toThrow(/preservation/);
  expect(() => decodeDocumentFormulaMove({...step, relocate: false, preserveReferenceHost: true}, budget())).toThrow(/preservation/);
  let invoked = 0;
  const accessor = {...step};
  Object.defineProperty(accessor, "preserveReferenceHost", {get() {invoked++; return true;}, enumerable: true});
  expect(() => decodeDocumentFormulaMove(accessor, budget())).toThrow(); expect(invoked).toBe(0);
});
