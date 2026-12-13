import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {equalData} from "./internal/equal-data";
import type {Immutable} from "./internal/owned-data";
import type {CalculationBudget, CalculationLimits} from "./model/calculation-limits";
import type {WorkbookState} from "./model/workbook";
import {planCalculatedState} from "./prepare-calculated-state";
import {EMPTY_ROW_VISIBILITY, readSheetRowVisibility} from "./read-sheet-filtered-rows";

/** Root calculation authority: values must reflect the current row visibility
 * before a snapshot writer reads them and before a candidate is published. */
export function* ensureVisibilityCalculated(state: Immutable<WorkbookState>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget,
  options: {readonly replaySeeds?: boolean} = {}) {
  if (Object.keys(state.document.sheets).every(id =>
    equalData(readSheetRowVisibility(state.document, id), state.calculation.visibility[id] ?? EMPTY_ROW_VISIBILITY)))
    return {status: "prepared" as const, state};
  return yield* planCalculatedState(state, {}, registry, limits, budget, true,
    {visibilityChanged: true, includeVolatile: false,
      ...(options.replaySeeds ? {replayEvaluations: state.calculation.formulaEvaluations} : {})});
}
