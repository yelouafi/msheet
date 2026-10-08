import type { ConditionalFormatRule } from "@msheet/core/types";
import type { CalculationBudget } from "../model/calculation-limits";
import { ownData, type Immutable } from "../internal/owned-data";

/** Remove whole rules by stable identity; range subtraction is a separate command. */
export function prepareConditionalFormatRemoval(current: readonly Immutable<ConditionalFormatRule>[],
  ruleIds: readonly string[], budget: CalculationBudget) {
  if (!Array.isArray(ruleIds) || ruleIds.some(id => typeof id !== "string" || !id.trim()))
    throw new TypeError("Expected conditional-format rule IDs.");
  if (!ruleIds.length) return current;
  budget.charge("maxMaterializedCells", ruleIds.length + current.length);
  const removed = new Set(ruleIds), existing = new Set(current.map(rule => rule.id));
  if (removed.size && [...removed].some(id => !existing.has(id)))
    throw new TypeError("A conditional-format rule does not exist on this worksheet.");
  return ownData(current.filter(rule => !removed.has(rule.id)));
}
