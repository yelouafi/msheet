import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import {readSlicerMembers} from "./features/slicer-members";
import {ownData, type Immutable} from "./internal/owned-data";
import type {WorkbookState} from "./model/workbook";
import type {CalculationBudget} from "./model/calculation-limits";
/** Effective members before report filtering, from the retained source version.
 * Kept separate from the lightweight inspector so only open editors pay for it. */
export function readPivotMembers(state: Immutable<WorkbookState>, pivotId: string, fieldId: string, budget: CalculationBudget, scope: "effective" | "source" = "effective", numericBackend: NumericBackend = numberBackend) {
  budget.charge("maxCellReads", 1);
  if (!Object.hasOwn(state.document.pivotTables, pivotId) || !Object.hasOwn(state.calculation.pivots, pivotId)) return null;
  const retained = state.calculation.pivots[pivotId];
  if (scope !== "effective" && scope !== "source") return null;
  if (scope === "source") {
    budget.charge("maxCellReads", retained.sourceSnapshot.fields.length);
    const field = retained.sourceSnapshot.fields.find(item => item.id === fieldId);
    if (!field) return null;
    const source = readSlicerMembers({pivotId, field, records: retained.sourceSnapshot.records, selectedMemberKeys: undefined}, budget, numericBackend);
    return ownData({field, members: source.members.map(member => ({fieldId, value: member.value, count: member.count})),
      sourceRevision: retained.sourceRevision, resultRevision: retained.resultRevision, locale: retained.locale});
  }
  budget.charge("maxCellReads", retained.fields.length);
  const field = retained.fields.find(item => item.id === fieldId);
  if (!field) return null;
  const members: typeof retained.sourceMembers[number][] = [];
  for (const member of retained.sourceMembers) {
    budget.charge("maxCellReads", 1);
    if (member.fieldId !== fieldId) continue;
    budget.charge("maxMaterializedCells", 1);
    members.push(member);
  }
  return ownData({field, members, sourceRevision: retained.sourceRevision, resultRevision: retained.resultRevision, locale: retained.locale});
}
export type WorkbookPivotMembers = NonNullable<ReturnType<typeof readPivotMembers>>;
