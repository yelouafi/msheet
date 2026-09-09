import {rewriteConditionalFormatConditionFormulas} from "@msheet/core/conditional-format-formulas";
import type {ConditionalFormatCondition} from "@msheet/core/types";
import type {CalculationBudget} from "../model/calculation-limits";
import {detachData} from "../internal/detach-data";
import {ownData, type Immutable} from "../internal/owned-data";

/** Update every condition operand and its slot key together. Distinct retained
 * programs must remain distinct even when their displayed expressions coincide.
 * Parentheses disambiguate those keys without changing expression semantics. */
export function projectConditionalFormatSlots<Slot extends {readonly formula: string}>(
  condition: Immutable<ConditionalFormatCondition>, slots: readonly Slot[],
  project: (slot: Slot) => string, budget: CalculationBudget) {
  const labels = new Map<string, string>(), used = new Set<string>();
  const projected = slots.map(slot => {
    let formula = project(slot);
    while (used.has(formula)) {
      budget.charge("maxExpressionSteps", formula.length + 2);
      formula = `=(${formula.slice(1)})`;
    }
    budget.charge("maxMaterializedCells", 1);
    used.add(formula); labels.set(slot.formula, formula);
    return {...slot, formula};
  });
  return ownData({condition: rewriteConditionalFormatConditionFormulas(detachData<ConditionalFormatCondition>(condition), formula => {
    const label = labels.get(formula);
    if (label === undefined) throw new TypeError("Missing conditional-format formula slot.");
    return label;
  }), slots: projected});
}
