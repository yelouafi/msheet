import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";
import type { SheetObject } from "./model/chart";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";

import { preparePivotRemoval } from "./features/pivot-removal";
import { ownData, type Immutable } from "./internal/owned-data";
import type { Preparation } from "./internal/command-coordinator";
import type { WorkbookState } from "./model/workbook";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import {planPivotDefinitionCalculation, type PivotDefinitionCalculationPreparation} from "./prepare-pivot-definition-calculation";

/** Removing a slicer removes its owned filters and refreshes their surviving
 * Pivot owners in the same private transaction, including manual reports. */
export function prepareSlicerDeletion(...args: Parameters<typeof planSlicerDeletion>): Preparation<WorkbookState> {
  return runPivotCalculationPlan(planSlicerDeletion(...args));
}

export function* planSlicerDeletion(base: Immutable<WorkbookState>, state: Immutable<WorkbookState>, ids: readonly string[],
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, now: Date, budget: CalculationBudget): PivotCalculationPlan<PivotDefinitionCalculationPreparation> {
  try {
    if (!Array.isArray(ids)) throw new TypeError("Expected slicer IDs.");
    budget.charge("maxMaterializedCells", ids.length);
    const removed = new Set(ids), document = state.document;
    for (const id of removed) {
      budget.charge("maxCellReads", 1);
      if (typeof id !== "string" || !Object.hasOwn(document.sheetObjects, id) || document.sheetObjects[id].kind !== "slicer")
        throw new TypeError("Slicer does not exist.");
      const protection = document.sheets[document.sheetObjects[id].sheetId].protection;
      if (protection && !protection.permissions.editObjects)
        return {status: "rejected", code: "worksheetProtected", message: "Worksheet protection prevents deleting slicers."};
    }
    if (!removed.size) return {status: "unchanged"};
    const objects: Record<string, Immutable<SheetObject>> = Object.create(null);
    for (const id in document.sheetObjects) {
      if (!Object.hasOwn(document.sheetObjects, id)) continue;
      budget.charge("maxMaterializedCells", 1);
      if (!removed.has(id)) objects[id] = document.sheetObjects[id];
    }
    for (const id in document.pivotTables) {
      if (!Object.hasOwn(document.pivotTables, id)) continue;
      const pivot = document.pivotTables[id];
      budget.charge("maxMaterializedCells", 1 + pivot.definition.filters.length);
      for (const filter of pivot.definition.filters) {
        budget.charge("maxCellReads", 1);
        if (filter.kind !== "slicerItems" || !removed.has(filter.slicerId)) continue;
        const protection = document.sheets[pivot.sheetId].protection;
        if (protection && !protection.permissions.pivotTables)
          return {status: "rejected", code: "worksheetProtected", message: "Worksheet protection prevents changing a connected Pivot filter."};
      }
    }
    const pivots = preparePivotRemoval(document.pivotTables, [], [...removed]);
    const candidate = ownData({...state, document: {...document, sheetObjects: objects, pivotTables: pivots.pivots}});
    return pivots.refreshPivotIds.length
      ? yield* planPivotDefinitionCalculation(base, candidate, pivots.refreshPivotIds, registry, limits, now, budget)
      : {status: "prepared", state: candidate};
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof TypeError) return {status: "rejected", code: "invalidSlicerDeletion", message: error.message};
    throw error;
  }
}
