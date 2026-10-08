import {ownData, type Immutable} from "../internal/owned-data";
import type {RuleFormulaBindingSlot} from "../model/rule-formula-binding";
import type {CalculationBudget} from "../model/calculation-limits";
type Sheet = {readonly id: string; readonly name: string};
/** Switch the live owner after historical replay. Explicit sheet qualifiers are
 * not renamed when copying a range to another sheet. */
export function rehostRuleFormulaBindings(slots: readonly Immutable<RuleFormulaBindingSlot>[], source: Sheet, target: Sheet, budget: CalculationBudget) {
  if (![source.id, source.name, target.id, target.name].every(value => typeof value === "string" && value.trim()) || source.id === target.id && source.name === target.name)
    throw new TypeError("Invalid copied rule host transition.");
  budget.charge("maxExpressionSteps", source.id.length + source.name.length + target.id.length + target.name.length);
  const sourceHost = {id: source.id, name: source.name}, targetHost = {id: target.id, name: target.name};
  return ownData(slots.map(slot => {
    budget.charge("maxMaterializedCells", 1);
    return {...slot, bindings: slot.bindings.map(binding => {
      if (binding.basis.host.id !== source.id) throw new TypeError("Copied rule source host mismatch.");
      budget.charge("maxMaterializedCells", binding.transforms.length + 3);
      return {...binding, basis: {...binding.basis, referenceHost: binding.basis.referenceHost ?? binding.basis.host, host: targetHost},
        transforms: [...binding.transforms, {kind: "rehost" as const, source: sourceHost, target: targetHost}]};
    })};
  }));
}
