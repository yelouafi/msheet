import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";
import { PivotSourceResolutionError } from "@msheet/pivot";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { WorkbookCommand } from "./commands";
import { preparePivotSourceDefinition } from "./features/pivot-source-definition";
import type { Preparation } from "./internal/command-coordinator";
import { equalData } from "./internal/equal-data";
import { ownData, type Immutable } from "./internal/owned-data";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import type { WorkbookState } from "./model/workbook";
import { captureCandidatePivotSource } from "./prepare-pivot-refresh";
import { planSettledPivotRefresh } from "./prepare-settled-pivot-refresh";

/** Explicit source edits refresh every consumer, including manual Pivots. Source
 * revision stamping remains at the final command boundary. */
export function preparePivotSourceEdit(...args: Parameters<typeof planPivotSourceEdit>): Preparation<WorkbookState> {
  return runPivotCalculationPlan(planPivotSourceEdit(...args));
}

export function* planPivotSourceEdit(commandBase: Immutable<WorkbookState>, candidate: Immutable<WorkbookState>,
  command: Immutable<Extract<WorkbookCommand, {kind: "pivot.setSources"}>>, registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits, now: Date, budget: CalculationBudget): PivotCalculationPlan<Preparation<WorkbookState>> {
  if (!Array.isArray(command.updates) || command.updates.some(update => !update || typeof update.sourceId !== "string")
    || new Set(command.updates.map(update => update.sourceId)).size !== command.updates.length)
    return {status: "rejected", code: "invalidPivotSourceUpdates", message: "Expected unique source updates."};
  const sources = {...candidate.document.pivotSources}, changed = new Set<string>();
  for (const {sourceId, source} of command.updates) {
    if (!Object.hasOwn(sources, sourceId)) return {status: "rejected", code: "missingPivotSource", message: "The Pivot source does not exist."};
    const prepared = preparePivotSourceDefinition(sourceId, sources[sourceId].revision, source);
    if (prepared.status === "rejected") return prepared;
    if (equalData(prepared.source, sources[sourceId])) continue;
    sources[sourceId] = prepared.source; changed.add(sourceId);
  }
  if (!changed.size) return {status: "unchanged"};
  const prepared = ownData({...candidate, document: {...candidate.document, pivotSources: sources}});
  try {
    for (const sourceId of changed) {
      const captured = captureCandidatePivotSource(prepared, sourceId, budget);
      const fields = new Set(captured.fields.map(field => field.id));
      for (const object of Object.values(prepared.document.sheetObjects)) {
        if (object.kind === "slicer" && object.slicer.sourceId === sourceId && !fields.has(object.slicer.fieldId))
          return {status: "rejected", code: "pivotSourceFieldInUse", message: "The source edit removes a field used by a slicer."};
      }
    }
    const ids = Object.values(prepared.document.pivotTables).filter(pivot => changed.has(pivot.sourceId)).map(pivot => pivot.id);
    return ids.length ? yield* planSettledPivotRefresh(commandBase, prepared, ids, registry, limits, now, budget) : {status: "prepared", state: prepared};
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof PivotSourceResolutionError) return {status: "rejected", code: error.code, message: error.message};
    throw error;
  }
}
