import {expect, it} from "vitest";
import {rehostRuleFormulaBindings} from "../features/rehost-rule-formula-bindings";
import {prepareStructuralFormulaBindings, readStructuralFormulaBinding, extendStructuralFormulaBindings, deleteStructuralFormulaBindingSheet} from "../features/structural-formula-bindings";
import {decodeDocumentFormulaBinding} from "../features/document-formula-binding";
import {AxisSplice} from "../internal/axis-splice";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const source = {id: "s", name: "Source"}, target = {id: "t", name: "Target"};
function setup() {
  const formula = "=A3+Source!A3", anchor = {row: 0, col: 0};
  const bindings = prepareStructuralFormulaBindings({formula, anchor, host: source, target: source},
    [{start: anchor, end: anchor}], "row", new AxisSplice("insert", 10, 1, 1), budget());
  return rehostRuleFormulaBindings([{formula, bindings}], source, target, budget())[0].bindings[0];
}
it("replays source edits before switching the owner and keeps explicit source qualifiers", () => {
  const binding = setup();
  expect(readStructuralFormulaBinding(binding, {row: 0, col: 0}, budget())).toBe("=A4+Source!A4");
  const decoded = decodeDocumentFormulaBinding(JSON.parse(JSON.stringify(binding)), target.id, {rows: 20, cols: 10}, budget());
  expect(decoded).toEqual(binding);
  const later = extendStructuralFormulaBindings([decoded], target, "row", new AxisSplice("insert", 20, 1, 1), budget())[0];
  expect(readStructuralFormulaBinding(later, {row: 0, col: 0}, budget())).toBe("=A5+Source!A4");
});
it("invalidates explicit source references after deletion without retiring the copied owner", () => {
  const binding = setup();
  const deleted = deleteStructuralFormulaBindingSheet([binding], source.id, source.name, budget())[0];
  expect(readStructuralFormulaBinding(deleted, {row: 0, col: 0}, budget())).toBe("=A4+#REF!");
  expect(decodeDocumentFormulaBinding(JSON.parse(JSON.stringify(deleted)), target.id, {rows: 20, cols: 10}, budget())).toEqual(deleted);
});
it("rejects inconsistent persisted host transitions and mismatched copy sources", () => {
  const binding = setup();
  const broken = {...binding, transforms: [...binding.transforms.slice(0, -1), {kind: "rehost", source, target: {id: "wrong", name: "Wrong"}}]};
  expect(() => decodeDocumentFormulaBinding(broken, target.id, {rows: 20, cols: 10}, budget())).toThrow("host transition");
  expect(() => rehostRuleFormulaBindings([{formula: "=A1", bindings: [binding]}], source, target, budget())).toThrow("source host");
});
