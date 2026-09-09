import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { prepareSheetObjectRemoval } from "./features/sheet-object-removal";
import { preparePivotRemoval } from "./features/pivot-removal";
import { ownData, type Immutable } from "./internal/owned-data";
import type { Preparation } from "./internal/command-coordinator";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import {planCalculatedState} from "./prepare-calculated-state";
import {planPivotDefinitionCalculation, type PivotDefinitionCalculationPreparation} from "./prepare-pivot-definition-calculation";

/** Remove reports, not their reusable data sources. Preserve the old generated
 * projection until calculation can invalidate readers of its removed regions. */
export function preparePivotDeletion(...args: Parameters<typeof planPivotDeletion>): Preparation<WorkbookState> {
  return runPivotCalculationPlan(planPivotDeletion(...args));
}

export function* planPivotDeletion(commandBase: Immutable<WorkbookState>, candidate: Immutable<WorkbookState>, pivotIds: readonly string[],
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, now: Date, budget: CalculationBudget): PivotCalculationPlan<PivotDefinitionCalculationPreparation> {
  if (!Array.isArray(pivotIds) || pivotIds.some(id => typeof id !== "string" || !id.length))
    return {status: "rejected", code: "invalidPivotDeletion", message: "Expected a list of PivotTable IDs."};
  const ids = [...new Set(pivotIds)];
  if (!ids.length) return {status: "unchanged"};
  for (const id of ids) if (!Object.hasOwn(candidate.document.pivotTables, id))
    return {status: "rejected", code: "missingPivot", message: "The PivotTable does not exist."};
  const objects = prepareSheetObjectRemoval({objects: candidate.document.sheetObjects,
    removedTables: [], removedPivots: ids});
  const authored = preparePivotRemoval(candidate.document.pivotTables, ids, objects.removedObjectIds);
  const pivots = {...candidate.calculation.pivots};
  for (const id of ids) delete pivots[id];
  const calculated = (yield* planCalculatedState(ownData({...candidate, document: {...candidate.document,
    pivotTables: authored.pivots, sheetObjects: objects.objects}, calculation: {...candidate.calculation, pivots}}),
    {}, registry, limits, now, budget, true, {pivotDataChanged: true}));
  if (calculated.status !== "prepared" || !authored.refreshPivotIds.length) return calculated;
  return yield* planPivotDefinitionCalculation(commandBase, ownData(calculated.state), authored.refreshPivotIds, registry, limits, now, budget);
}
