import type { RectBounds } from "@msheet/core/bounds";
import type { RuleFormulaBindingSlot, StructuralFormulaBinding } from "../model/rule-formula-binding";
import { prepareRowRangeGroups } from "../internal/row-range-permutation";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Carry each source program to its destination and translate relative refs once.
 * The caller owns one validated row permutation; no rule identities are split. */
export function prepareRowRuleFormulaPermutation(slots: readonly Immutable<RuleFormulaBindingSlot>[], bounds: Immutable<RectBounds>,
  destinations: ReadonlyMap<number, number>, budget: CalculationBudget) {
  const result: RuleFormulaBindingSlot[] = [];
  for (const slot of slots) {
    const bindings: StructuralFormulaBinding[] = [];
    for (const binding of slot.bindings) {
      const groups = prepareRowRangeGroups([binding.range], bounds, destinations, budget);
      for (const group of groups) for (const range of group.ranges) {
        budget.charge("maxMaterializedCells", binding.transforms.length + 2);
        bindings.push({...binding, range, transforms: group.offset === 0 ? binding.transforms : [...binding.transforms,
          {kind: "translate", axis: "row", sourceStart: range.start.row - group.offset, destinationStart: range.start.row}]});
      }
    }
    budget.charge("maxMaterializedCells", 1);
    result.push({formula: slot.formula, bindings});
  }
  return ownData(result);
}
