import type { DataValidationRule } from "@msheet/core/types";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Keep authored validation rules, but permanently mark a removed range owner.
 * A later sheet with a similar name or ID must not silently reconnect the list. */
export function prepareValidationSourceRemoval(rules: readonly Immutable<DataValidationRule>[] | undefined,
  sheetId: string, budget: CalculationBudget) {
  if (!rules) return rules;
  let changed = false;
  const next = rules.map(rule => {
    budget.charge("maxCellReads", 1);
    const condition = rule.condition;
    if (condition.kind !== "list" || condition.source.kind !== "range"
      || condition.source.sheetId !== sheetId || condition.source.broken) return rule;
    changed = true;
    return ownData({...rule, condition: {...condition, source: {...condition.source, broken: {code: "deletedRange" as const}}}});
  });
  if (!changed) return rules;
  budget.charge("maxMaterializedCells", rules.length);
  return ownData(next);
}
