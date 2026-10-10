import {runPivotCalculationPlan, type PivotCalculationPlan} from "./internal/pivot-calculation-plan";
import { prepareNameGridGrowth } from "./features/name-grid-growth";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { Preparation } from "./internal/command-coordinator";
import { ownData, type Immutable } from "./internal/owned-data";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import { isPivotRefreshFor, type PreparedPivotRefresh } from "./prepare-pivot-refresh";
import {planCalculatedState} from "./prepare-calculated-state";
import {isUnchangedPivotRangeRelocation} from "./features/pivot-result-relocation";

/** Assemble one provisional refresh pass. `replaySeeds` (document loading) keeps every
 * recalculated formula on the time and seed it saved, never the document-wide stamp. Revisions derive from the command's
 * original base, never the previous pass. Only the command coordinator can
 * publish the final candidate after scheduling and validation are complete. */
export function *planPivotRefreshInstallation(
  commandBase: Immutable<WorkbookState>,
  candidate: Immutable<WorkbookState>,
  proposal: PreparedPivotRefresh,
  registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits,
  now: Date,
  budget: CalculationBudget,
  options: {readonly replaySeeds?: boolean} = {},
): PivotCalculationPlan<Preparation<WorkbookState>> {
  if (!isPivotRefreshFor(proposal, candidate)) return {status: "rejected", code: "stalePivotRefresh", message: "The Pivot refresh was not prepared against this candidate."};
  const pivots = {...candidate.calculation.pivots};
  for (const [id, result] of Object.entries(proposal.results)) {
    const previous = commandBase.calculation.pivots[id];
    const resultRevision = isUnchangedPivotRangeRelocation(previous, result, budget)
      ? previous!.resultRevision : (previous?.resultRevision ?? 0) + 1;
    if (!Number.isSafeInteger(resultRevision) || resultRevision < 1) return {status: "rejected", code: "pivotRevisionLimit", message: "The Pivot result revision cannot advance."};
    pivots[id] = ownData({...result, resultRevision, sourceRevision: result.sourceSnapshot.source.revision});
  }
  const sheets = {...candidate.document.sheets};
  for (const [id, grid] of Object.entries(proposal.grids)) {
    const sheet = sheets[id];
    if (grid.rows > sheet.gridRows || grid.cols > sheet.gridCols) sheets[id] = ownData({...sheet,
      gridRows: Math.max(sheet.gridRows, grid.rows), gridCols: Math.max(sheet.gridCols, grid.cols)});
  }
  const namedRanges = prepareNameGridGrowth(candidate.document.namedRanges, candidate.document.sheets, sheets, budget);
  return (yield* planCalculatedState(ownData({...candidate, document: {...candidate.document, sheets, namedRanges}, calculation: {...candidate.calculation, pivots}}),
    {}, registry, limits, now, budget, true, {includeVolatile: false, pivotDataChanged: true,
      ...(options.replaySeeds ? {replayEvaluations: candidate.calculation.formulaEvaluations} : {})}));
}

export function preparePivotRefreshInstallation(...args: Parameters<typeof planPivotRefreshInstallation>): Preparation<WorkbookState> {
  return runPivotCalculationPlan(planPivotRefreshInstallation(...args));
}
