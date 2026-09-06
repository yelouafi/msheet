import { preparePivotFilterOwnership } from "./features/pivot-filter-ownership";
import { PivotSourceResolutionError } from "@msheet/pivot";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { WorkbookCommand } from "./commands";
import { preparePivotDefinition } from "./features/pivot-definition";
import type { Preparation } from "./internal/command-coordinator";
import { equalData } from "./internal/equal-data";
import { ownData, type Immutable } from "./internal/owned-data";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import type { WorkbookState } from "./model/workbook";
import { captureCandidatePivotSource } from "./prepare-pivot-refresh";
import { prepareSettledPivotRefresh } from "./prepare-settled-pivot-refresh";

/** Multi-Pivot edits propose all new definitions before checking their joint
 * placement, allowing siblings to exchange occupied extents atomically. */
export function preparePivotDefinitionEdit(commandBase: Immutable<WorkbookState>, candidate: Immutable<WorkbookState>,
  command: Immutable<Extract<WorkbookCommand, {kind: "pivot.setDefinitions"}>>, registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits, now: Date, budget: CalculationBudget): Preparation<WorkbookState> {
  if (!Array.isArray(command.updates) || command.updates.some(update => !update || typeof update.pivotId !== "string")
    || new Set(command.updates.map(update => update.pivotId)).size !== command.updates.length)
    return {status: "rejected", code: "invalidPivotUpdates", message: "Expected unique PivotTable definition updates."};
  for (const {pivotId} of command.updates) if (!Object.hasOwn(candidate.document.pivotTables, pivotId))
    return {status: "rejected", code: "missingPivot", message: "The PivotTable does not exist."};
  const pivots = {...candidate.document.pivotTables}, changed: string[] = [];
  const sources = new Map<string, ReturnType<typeof captureCandidatePivotSource>>();
  try {
    for (const {pivotId, definition} of command.updates) {
      const pivot = pivots[pivotId];
      let source = sources.get(pivot.sourceId);
      if (!source) { source = captureCandidatePivotSource(candidate, pivot.sourceId, budget); sources.set(pivot.sourceId, source); }
      const prepared = preparePivotDefinition(source.fields, definition);
      if (prepared.status === "rejected") return prepared;
      const owned = preparePivotFilterOwnership(prepared.definition, pivot.definition.filters, budget);
      if (owned.status === "rejected") return owned;
      if (equalData(owned.definition, pivot.definition)) continue;
      changed.push(pivotId); pivots[pivotId] = ownData({...pivot, definition: owned.definition});
    }
    if (!changed.length) return {status: "unchanged"};
    return prepareSettledPivotRefresh(commandBase, ownData({...candidate, document: {...candidate.document, pivotTables: pivots}}), changed, registry, limits, now, budget);
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof PivotSourceResolutionError) return {status: "rejected", code: error.code, message: error.message};
    throw error;
  }
}
