import type { ConditionalFormatRule } from "@msheet/core/types";
import type { CalculationBudget } from "../model/calculation-limits";
import { ownData, type Immutable } from "../internal/owned-data";

/** The supplied IDs are the complete worksheet order, highest priority first. */
export function prepareConditionalFormatOrder(current: readonly Immutable<ConditionalFormatRule>[],
  ruleIds: readonly string[], budget: CalculationBudget) {
  if (!Array.isArray(ruleIds) || ruleIds.length !== current.length
    || ruleIds.some(id => typeof id !== "string" || !id.trim()))
    throw new TypeError("Expected every conditional-format rule ID exactly once.");
  budget.charge("maxMaterializedCells", current.length + ruleIds.length);
  const rules = new Map(current.map(rule => [rule.id, rule]));
  if (rules.size !== current.length || new Set(ruleIds).size !== current.length || ruleIds.some(id => !rules.has(id)))
    throw new TypeError("Expected every conditional-format rule ID exactly once.");
  if (ruleIds.every((id, index) => current[index].id === id && current[index].priority === index)) return current;
  return ownData(ruleIds.map((id, priority) => {
    const rule = rules.get(id)!;
    return rule.priority === priority ? rule : {...rule, priority};
  }));
}
