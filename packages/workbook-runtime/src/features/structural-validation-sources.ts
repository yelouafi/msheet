import type { AuthoredDataValidationRule as DataValidationRule } from "../model/workbook";
import type { AxisSplice } from "../internal/axis-splice";
import { projectStructuralRange } from "../internal/structural-range";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** List source references have their own sheet owner, independent of rule
 * coverage and formula anchors. Deleted sources remain explicit tombstones. */
export function prepareStructuralValidationSources(current: readonly Immutable<DataValidationRule>[] | undefined,
  sheetId: string, axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget) {
  if (!current) return current;
  const result: Immutable<DataValidationRule>[] = [];
  let changed = false;
  for (const rule of current) {
    budget.charge("maxCellReads", 1);
    budget.charge("maxMaterializedCells", 1);
    const condition = rule.condition;
    let next = rule;
    if (condition.kind === "list" && condition.source.kind === "range"
      && condition.source.sheetId === sheetId && !condition.source.broken) {
      const source = condition.source, range = projectStructuralRange(source.range, axis, splice);
      if (range !== source.range) {
        changed = true;
        next = ownData({...rule, condition: {...condition, source: range ? {...source, range}
          : {...source, broken: {code: "deletedRange" as const}}}});
      }
    }
    result.push(next);
  }
  return changed ? ownData(result) : current;
}
