import type {CalculatedPivot} from "../model/workbook";
import type {Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import type {preparePivotCalculation} from "./pivot-calculation";
import {matchesPivotCalculationData as matches} from "./pivot-calculation-cache";

/** A range relocation changes source coordinates, but need not create a new
 * report result. Compare captured records and the completed computation too:
 * identical totals alone do not prove identical drill-through or membership. */
export function isUnchangedPivotRangeRelocation(previous: Immutable<CalculatedPivot> | undefined,
  result: ReturnType<typeof preparePivotCalculation>, budget: CalculationBudget): boolean {
  if (!previous) return false;
  const a = previous.sourceSnapshot.source, b = result.sourceSnapshot.source;
  if (a.kind !== "range" || b.kind !== "range" || a.id !== b.id || a.refreshPolicy !== b.refreshPolicy
    || a.sheetId === b.sheetId && matches(a.range, b.range, budget)
    || !matches(a.fieldIds, b.fieldIds, budget)) return false;
  for (const axis of ["row", "col"] as const)
    if (a.range.end[axis] - a.range.start[axis] !== b.range.end[axis] - b.range.start[axis]) return false;
  const columnOffset = b.range.start.col - a.range.start.col;
  const relocatedFields = (fields: readonly object[]) => fields.map(field => {
    budget.charge("maxMaterializedCells", 1);
    return "sourceColumn" in field && typeof field.sourceColumn === "number"
      ? {...field, sourceColumn: field.sourceColumn + columnOffset} : field;
  });
  if (!matches(relocatedFields(previous.sourceSnapshot.fields), result.sourceSnapshot.fields, budget)
    || !matches(previous.sourceSnapshot.records, result.sourceSnapshot.records, budget)) return false;
  const {fields: oldFields, sourceSnapshot: _oldSnapshot, sourceRevision: _sourceRevision, resultRevision: _resultRevision, ...oldData} = previous;
  const {fields: newFields, sourceSnapshot: _newSnapshot, ...newData} = result;
  return matches(relocatedFields(oldFields), newFields, budget) && matches(oldData, newData, budget);
}
