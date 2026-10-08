import type { SheetObject } from "./model/chart";
import type { AuthoredPivot, CalculatedPivot, WorkbookState } from "./model/workbook";
import type { CalculationBudget } from "./model/calculation-limits";
import { ownData, type Immutable } from "./internal/owned-data";
import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";
import type { CommandRejection } from "./command-rejection";

type CopiedExternalReports = CommandRejection | {readonly status: "prepared";
  readonly reports: Readonly<Record<string, Immutable<AuthoredPivot>>>;
  readonly calculations: Readonly<Record<string, Immutable<CalculatedPivot>>>};

/** A copied selected control contributes the same predicate to its surviving
 * external reports. Reconstruct from retained inputs so copying never captures
 * newer live data in a manual report. */
export function prepareSheetCopyExternalReports(...args: Parameters<typeof planSheetCopyExternalReports>): CopiedExternalReports {
  return runPivotCalculationPlan(planSheetCopyExternalReports(...args));
}

export function* planSheetCopyExternalReports(state: Immutable<WorkbookState>,
  objectIds: Readonly<Record<string, string>>, objects: Readonly<Record<string, Immutable<SheetObject>>>, budget: CalculationBudget): PivotCalculationPlan<CopiedExternalReports> {
  const reports: Record<string, Immutable<AuthoredPivot>> = Object.create(null);
  const calculations: Record<string, Immutable<CalculatedPivot>> = Object.create(null);
  for (const [previousId, id] of Object.entries(objectIds)) {
    budget.charge("maxCellReads", 1);
    const object = objects[id];
    if (!object || object.kind !== "slicer" || object.slicer.selectedMemberKeys === undefined) continue;
    for (const pivotId of object.slicer.pivotTableIds) {
      budget.charge("maxDependencyEdges", 1);
      if (!Object.hasOwn(state.document.pivotTables, pivotId)) continue;
      const pivot = reports[pivotId] ?? state.document.pivotTables[pivotId]!;
      if (pivot.sourceId !== object.slicer.sourceId) throw new TypeError("Incompatible copied slicer connection.");
      const protection = state.document.sheets[pivot.sheetId]!.protection;
      if (protection && !protection.permissions.pivotTables)
        return {status: "rejected" as const, code: "worksheetProtected", message: "Worksheet protection prevents changing a connected Pivot filter."};
      const duplicate = (definition: Immutable<AuthoredPivot["definition"]>) => {
        budget.charge("maxCellReads", definition.filters.length);
        const template = definition.filters.find(filter => filter.kind === "slicerItems" && filter.slicerId === previousId);
        if (!template) return undefined;
        const filterId = `pivot-slicer-filter:${id}`;
        if (definition.filters.some(filter => filter.id === filterId)) throw new TypeError("Copied slicer filter identity conflicts with another filter.");
        budget.charge("maxMaterializedCells", definition.filters.length + 2);
        return ownData({...definition, filters: [...definition.filters, {...template, id: filterId, slicerId: id}]});
      };
      const definition = duplicate(pivot.definition);
      if (!definition) throw new TypeError("Missing original selected slicer filter.");
      budget.charge("maxMaterializedCells", 2);
      reports[pivotId] = ownData({...pivot, definition});
      const retained = calculations[pivotId] ?? state.calculation.pivots[pivotId];
      if (!retained) throw new TypeError("Missing external Pivot result.");
      const retainedDefinition = duplicate(retained.definitionSnapshot);
      // A stale result can predate the original selection. Its exact retained
      // computation remains authoritative until a real refresh is requested.
      if (retainedDefinition) {
        const result = yield {source: retained.sourceSnapshot, definition: retainedDefinition, locale: retained.locale, budget};
        calculations[pivotId] = ownData({...result, sourceRevision: retained.sourceRevision, resultRevision: retained.resultRevision});
      }
    }
  }
  return {status: "prepared" as const, reports: ownData(reports), calculations: ownData(calculations)};
}
