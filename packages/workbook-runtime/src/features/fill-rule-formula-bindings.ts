import type {RectBounds} from "@msheet/core/bounds";
import type {CalculationBudget} from "../model/calculation-limits";
import type {RuleFormulaBindingSlot, StructuralFormulaBinding} from "../model/rule-formula-binding";
import {ownData, type Immutable} from "../internal/owned-data";
import type {FillRangeGeometry} from "./fill-range-geometry";
import {projectFillRuleCoverage} from "./fill-rule-coverage";
import {copyStructuralFormulaBinding} from "./structural-formula-bindings";

/** Repeat each donor's resolved historical formula; retain source slot labels
 * and bases so later structural edits still compose in their original order. */
export function fillRuleFormulaBindings(slots: readonly Immutable<RuleFormulaBindingSlot>[], geometry: Immutable<FillRangeGeometry>,
  targets: readonly Immutable<RectBounds>[], budget: CalculationBudget) {
  const result: RuleFormulaBindingSlot[] = [];
  for (const slot of slots) {
    budget.charge("maxMaterializedCells", 1);
    const bindings: Immutable<StructuralFormulaBinding>[] = [];
    for (const binding of slot.bindings) {
      for (const {range, sourceStart, destinationStart, copy} of projectFillRuleCoverage([binding.range], geometry, targets, budget)) {
        if (!copy) {
          budget.charge("maxMaterializedCells", binding.transforms.length + 2);
          bindings.push(ownData({...binding, range, transforms: [...binding.transforms,
            {kind: "translate" as const, axis: geometry.axis, sourceStart, destinationStart}]}));
        } else bindings.push(copyStructuralFormulaBinding(binding, range, geometry.axis, geometry.sourceIndex, budget));
      }
    }
    result.push({formula: slot.formula, bindings});
  }
  return ownData(result);
}
