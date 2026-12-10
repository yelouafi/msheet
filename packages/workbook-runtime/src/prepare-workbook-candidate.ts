import {ensureVisibilityCalculated} from "./ensure-visibility-calculated";
import {readEnvironmentNumeric} from "./formula-environment";
import { PivotFormulaPreflightError } from "./features/pivot-rule-formula-reader";
import { validateDocumentSlicerFilters } from "./features/document-slicer-filters";
import { prepareChartNameSources } from "./features/chart-name-sources";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { Preparation } from "./internal/command-coordinator";
import { ownData, type Immutable } from "./internal/owned-data";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import type { CalculatedPivot, WorkbookState } from "./model/workbook";
import { planAutomaticPivotRefresh } from "./prepare-automatic-pivot-refresh";
import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";
import { preparePivotSourceRevisions } from "./prepare-pivot-source-revisions";
import { preparePivotFormatScopes } from "./prepare-pivot-format-scopes";

/** Finish a calculated private candidate against the original command base.
 * This is root lifecycle authority, never a feature capability. Calculation and
 * Pivot refresh retain the same budget, clock and revision base before publication.
 * `replaySeeds` is for document loading: formulas recalculated by a pass keep the
 * time and seed saved for them instead of taking the document-wide stamp. */
export function prepareWorkbookCandidate(...args: Parameters<typeof planWorkbookCandidate>): Preparation<WorkbookState> {
  return runPivotCalculationPlan(planWorkbookCandidate(...args));
}

export function* planWorkbookCandidate(base: Immutable<WorkbookState>, initial: Immutable<WorkbookState>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget,
  retainedPivots: Readonly<Record<string, Immutable<CalculatedPivot>>> = {},
  options: {readonly replaySeeds?: boolean} = {}): PivotCalculationPlan<Preparation<WorkbookState>> {
  const recalculated = yield* ensureVisibilityCalculated(initial, registry, limits, budget, options);
  if (recalculated.status !== "prepared") return recalculated;
  initial = ownData(recalculated.state);
  const refreshed = yield* planAutomaticPivotRefresh(base, initial, registry, limits, budget, retainedPivots, options);
  if (refreshed.status !== "prepared") return refreshed;
  let state = ownData(refreshed.state);
  try {
    state = preparePivotFormatScopes(state, budget, registry);
    if (state.document.namedRanges !== base.document.namedRanges || state.document.sheetObjects !== base.document.sheetObjects) {
      const sheetObjects = prepareChartNameSources(state.document.sheetObjects, state.document.namedRanges, budget);
      if (sheetObjects !== state.document.sheetObjects) state = ownData({...state, document: {...state.document, sheetObjects}});
    }
  } catch (error) {
    if (error instanceof PivotFormulaPreflightError) return {status: "rejected", code: "invalidPivotFormula", message: error.message};
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    throw error;
  }
  // Enforce cross-owner agreement after all command and settling work.
  if (state.document.sheetObjects !== base.document.sheetObjects || state.document.pivotTables !== base.document.pivotTables) {
    try { validateDocumentSlicerFilters(state.document.sheetObjects, state.document.pivotTables, budget, readEnvironmentNumeric(registry)); }
    catch (error) {
      if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
      if (error instanceof TypeError) return {status: "rejected", code: "invalidSlicerState", message: error.message};
      throw error;
    }
  }
  return preparePivotSourceRevisions(base, state, budget, retainedPivots);
}
