import {concreteEffectiveFormat} from "./model/resolved-format";
import {readEnvironmentNumeric} from "./formula-environment";
import { PivotFormulaPreflightError } from "./features/pivot-rule-formula-reader";
import { validateDocumentSlicerFilters } from "./features/document-slicer-filters";
import { prepareChartNameSources } from "./features/chart-name-sources";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { planFilterVisibility } from "./features/filter-visibility";
import type { Preparation } from "./internal/command-coordinator";
import { ownData, type Immutable } from "./internal/owned-data";
import { CalculationLimitError, isolateComputation, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import type { CalculatedPivot, WorkbookState } from "./model/workbook";
import { planAutomaticPivotRefresh } from "./prepare-automatic-pivot-refresh";
import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";
import { planCalculatedState } from "./prepare-calculated-state";
import { preparePivotSourceRevisions } from "./prepare-pivot-source-revisions";
import { createCandidateFormatReader } from "./create-candidate-format-reader";
import { preparePivotFormatScopes } from "./prepare-pivot-format-scopes";

/** Finish a calculated private candidate against the original command base.
 * This is root lifecycle authority, never a feature capability. All settling
 * passes retain the same budget, clock and revision base before publication.
 * `replaySeeds` is for document loading: formulas recalculated by a pass keep the
 * time and seed saved for them instead of taking the document-wide stamp. */
export function prepareWorkbookCandidate(...args: Parameters<typeof planWorkbookCandidate>): Preparation<WorkbookState> {
  return runPivotCalculationPlan(planWorkbookCandidate(...args));
}

export function* planWorkbookCandidate(base: Immutable<WorkbookState>, initial: Immutable<WorkbookState>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, now: Date, budget: CalculationBudget,
  retainedPivots: Readonly<Record<string, Immutable<CalculatedPivot>>> = {},
  options: {readonly replaySeeds?: boolean} = {}): PivotCalculationPlan<Preparation<WorkbookState>> {
  let candidate = initial;
  // Filtering and visibility-aware calculation may affect each other's inputs,
  // including Pivot outputs. Settle private candidates with one shared budget.
  for (let pass = 0; pass < limits.maxDynamicDepth; pass++) {
    const settled = yield* planAutomaticPivotRefresh(base, candidate, registry, limits, now, budget, retainedPivots, options);
    if (settled.status !== "prepared") return settled;
    let state = ownData(settled.state);
    const filteredRows = {...state.calculation.filteredRows};
    let changed = false;
    try {
      state = preparePivotFormatScopes(state, budget, registry);
      if (state.document.namedRanges !== base.document.namedRanges || state.document.sheetObjects !== base.document.sheetObjects) {
        const sheetObjects = prepareChartNameSources(state.document.sheetObjects, state.document.namedRanges, budget);
        if (sheetObjects !== state.document.sheetObjects) state = ownData({...state, document: {...state.document, sheetObjects}});
      }
      const tables = Object.values(state.document.tables);
      // Recreate snapshot caches after each calculation/visibility pass. Lazy
      // construction keeps non-color filters independent of formatting work.
      let formats: ReturnType<typeof createCandidateFormatReader> | undefined;
      for (const [sheetId, sheet] of Object.entries(state.document.sheets)) {
        const previous = filteredRows[sheetId] ?? {};
        // Each format read is one computation (its own limits when loading a document); a tall range yields to the host.
        const next = yield* planFilterVisibility({sheet, tables, calculated: state.calculation.cells[sheetId] ?? null,
          generated: state.calculation.generated[sheetId], previous,
          readEffectiveFormat: (row, col) => {
            formats ??= createCandidateFormatReader(state, registry, now, budget, limits, true);
            return isolateComputation(budget, () => concreteEffectiveFormat(formats!.read(sheetId, {row, col})));
          }}, budget);
        if (next !== previous) {filteredRows[sheetId] = next; changed = true;}
      }
    } catch (error) {
      if (error instanceof PivotFormulaPreflightError) return {status: "rejected", code: "invalidPivotFormula", message: error.message};
      if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
      throw error;
    }
    if (!changed) {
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
    const recalculated = (yield* planCalculatedState(ownData({...state, calculation: {...state.calculation, filteredRows}}), {}, registry, limits, now, budget,
      true, {visibilityChanged: true, includeVolatile: false,
      ...(options.replaySeeds ? {replayEvaluations: state.calculation.formulaEvaluations} : {})}));
    if (recalculated.status !== "prepared") return recalculated;
    candidate = ownData(recalculated.state);
  }
  return {status: "rejected", code: "filterCalculationDidNotSettle", message: "Filtering and calculation did not settle within the command limit."};
}
