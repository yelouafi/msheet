import { PivotSourceResolutionError } from "@msheet/pivot";
import {pivotSourceInputsChanged} from "./features/pivot-source-changes";
import {readPivotSourceInputs} from "./pivot-source-inputs";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { Preparation } from "./internal/command-coordinator";
import { equalData } from "./internal/equal-data";
import { ownData, type Immutable } from "./internal/owned-data";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import type { CalculatedPivot, WorkbookState } from "./model/workbook";
import { captureCandidatePivotSource } from "./prepare-pivot-refresh";
import { prepareCandidatePivotOrder } from "./prepare-pivot-order";
import { planSettledPivotRefresh } from "./prepare-settled-pivot-refresh";
import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";

/** Finish a whole command, including a batch, before publication. Manual results
 * retain their captures unless explicitly refreshed. Automatic results follow
 * the completed source values, including changes caused by other Pivot results. */
export function prepareAutomaticPivotRefresh(
  ...args: Parameters<typeof planAutomaticPivotRefresh>
): Preparation<WorkbookState> {
  return runPivotCalculationPlan(planAutomaticPivotRefresh(...args));
}

export function* planAutomaticPivotRefresh(
  commandBase: Immutable<WorkbookState>, candidate: Immutable<WorkbookState>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, now: Date, budget: CalculationBudget,
  retainedPivots: Readonly<Record<string, Immutable<CalculatedPivot>>> = {},
  options: {readonly replaySeeds?: boolean} = {},
): PivotCalculationPlan<Preparation<WorkbookState>> {
  const automatic = Object.values(candidate.document.pivotTables).filter(pivot =>
    candidate.document.pivotSources[pivot.sourceId]?.refreshPolicy === "onSourceChange").map(pivot => pivot.id);
  // A copied manual result was reconstructed from historical inputs, not
  // explicitly refreshed. Match the exact result so subsequent replacement
  // invalidates this operation-local hint; automatic sources always settle.
  const scheduled = new Set(Object.keys(candidate.calculation.pivots).filter(id =>
    candidate.calculation.pivots[id] !== commandBase.calculation.pivots[id]
    && !(Object.hasOwn(retainedPivots, id) && retainedPivots[id] === candidate.calculation.pivots[id]
      && candidate.document.pivotSources[candidate.document.pivotTables[id].sourceId]?.refreshPolicy === "manual")));
  if (!automatic.length && !scheduled.size) return {status: "prepared", state: candidate};
  const watched = [...new Set([...automatic, ...scheduled])];
  let current = candidate;
  let localeChanged = commandBase.document.settings.locale !== candidate.document.settings.locale;
  try {
    for (;;) {
      budget.charge("maxDependencyEdges", 1);
      const captures = new Map<string, ReturnType<typeof captureCandidatePivotSource> | null>();
      const unchangedInputs = new Map<string, boolean>();
      let dirty = false;
      for (const id of watched) {
        const pivot = current.document.pivotTables[id];
        const retained = current.calculation.pivots[id], originalSource = commandBase.document.pivotSources[pivot.sourceId];
        // A published, current capture remains valid when its complete source
        // inputs are unchanged. Check once per shared source and avoid allocating
        // another record set for unrelated edits. New/stale results still resolve.
        if (!localeChanged && retained && retained === commandBase.calculation.pivots[id]
          && retained.sourceSnapshot.source.id === pivot.sourceId && retained.locale === current.document.settings.locale
          && originalSource === current.document.pivotSources[pivot.sourceId]
          && retained.sourceRevision === originalSource.revision) {
          let unchanged = unchangedInputs.get(pivot.sourceId);
          if (unchanged === undefined) {
            unchanged = !pivotSourceInputsChanged(readPivotSourceInputs(commandBase, pivot.sourceId), readPivotSourceInputs(current, pivot.sourceId), budget);
            unchangedInputs.set(pivot.sourceId, unchanged);
          }
          if (unchanged) continue;
        }
        if (!captures.has(pivot.sourceId)) {
          try { captures.set(pivot.sourceId, captureCandidatePivotSource(current, pivot.sourceId, budget)); }
          catch (error) {
            if (!(error instanceof PivotSourceResolutionError)) throw error;
            // The refresh scheduler may repair this source through upstream work.
            captures.set(pivot.sourceId, null);
          }
        }
        const captured = captures.get(pivot.sourceId);
        if (localeChanged || !captured || !equalData(captured, current.calculation.pivots[id]?.sourceSnapshot)) {
          scheduled.add(id); dirty = true;
        }
      }
      if (!dirty) {
        // Matching values do not prove an acyclic dependency graph. Include all
        // automatic providers, even those whose current numbers did not change.
        const order = prepareCandidatePivotOrder(current, [...new Set([...automatic, ...scheduled])], budget);
        return order.status === "rejected" ? order : {status: "prepared", state: current};
      }
      const refreshed = yield* planSettledPivotRefresh(commandBase, current, [...scheduled], registry, limits, now, budget, {}, options);
      if (refreshed.status !== "prepared") return refreshed;
      current = ownData(refreshed.state);
      localeChanged = false;
    }
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    throw error;
  }
}
