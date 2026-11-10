import type { AuthoredDataValidationRule as DataValidationRule } from "../model/workbook";
import { referenceAxisSplice, type AxisSplice } from "../internal/axis-splice";
import { projectWorksheetReferenceInterval } from "../internal/structural-range";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** List source references have their own sheet owner, independent of rule
 * coverage and formula anchors. Deleted sources remain explicit tombstones. */
export function prepareStructuralValidationSources(current: readonly Immutable<DataValidationRule>[] | undefined,
  sheetId: string, axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget) {
  if (!current) return current;
  splice = referenceAxisSplice(splice, axis);
  const result: Immutable<DataValidationRule>[] = [];
  let changed = false;
  for (const rule of current) {
    budget.charge("maxCellReads", 1);
    budget.charge("maxMaterializedCells", 1);
    const condition = rule.condition;
    let next = rule;
    if (condition.kind === "list" && condition.source.kind === "range"
      && condition.source.sheetId === sheetId && !condition.source.broken) {
      const source = condition.source, interval = projectWorksheetReferenceInterval(source.range, axis, splice);
      const forward = source.range.start[axis] <= source.range.end[axis];
      const start = interval?.[forward ? 0 : 1], end = interval?.[forward ? 1 : 0];
      const range = start === undefined || end === undefined ? null
        : start === source.range.start[axis] && end === source.range.end[axis] ? source.range
        : ownData({...source.range, start: {...source.range.start, [axis]: start}, end: {...source.range.end, [axis]: end}});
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
