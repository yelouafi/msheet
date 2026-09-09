import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {Preparation} from "./internal/command-coordinator";
import type {Immutable} from "./internal/owned-data";
import type {PivotCalculationPlan} from "./internal/pivot-calculation-plan";
import type {CalculationBudget, CalculationLimits} from "./model/calculation-limits";
import type {CalculatedPivot, WorkbookState} from "./model/workbook";
import type {RetainedPivotSources} from "./prepare-pivot-refresh";
import {planSettledPivotRefresh} from "./prepare-settled-pivot-refresh";

export type PivotDefinitionCalculationPreparation = Preparation<WorkbookState> & {
  readonly retainedPivots?: Readonly<Record<string, Immutable<CalculatedPivot>>>;
};

/** Definition changes recalculate manual reports from their published data.
 * Automatic reports still settle current source values. Retained identities
 * survive finalization only until another command replaces that exact result. */
export function* planPivotDefinitionCalculation(base: Immutable<WorkbookState>, candidate: Immutable<WorkbookState>,
  ids: readonly string[], registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, now: Date,
  budget: CalculationBudget): PivotCalculationPlan<PivotDefinitionCalculationPreparation> {
  const retainedSources: Record<string, RetainedPivotSources[string]> = Object.create(null);
  for (const id of ids) {
    budget.charge("maxCellReads", 1);
    const pivot = candidate.document.pivotTables[id], result = candidate.calculation.pivots[id];
    if (result && candidate.document.pivotSources[pivot.sourceId]?.refreshPolicy === "manual") retainedSources[id] = result.sourceSnapshot;
  }
  const result = yield* planSettledPivotRefresh(base, candidate, ids, registry, limits, now, budget, retainedSources);
  if (result.status !== "prepared") return result;
  const retainedPivots: Record<string, Immutable<CalculatedPivot>> = Object.create(null);
  for (const id of Object.keys(retainedSources)) retainedPivots[id] = result.state.calculation.pivots[id];
  return {...result, retainedPivots};
}
