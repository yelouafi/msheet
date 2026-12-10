import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {equalData} from "./internal/equal-data";
import type {Immutable} from "./internal/owned-data";
import type {CalculationBudget, CalculationLimits} from "./model/calculation-limits";
import type {WorkbookState} from "./model/workbook";
import {planCalculatedState} from "./prepare-calculated-state";
import {readSheetFilteredRows} from "./read-sheet-filtered-rows";

/** Root calculation authority: values must reflect the current snapshot union
 * before a snapshot writer reads them and before a candidate is published. */
export function* ensureVisibilityCalculated(state: Immutable<WorkbookState>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget,
  options: {readonly replaySeeds?: boolean} = {}) {
  if (Object.keys(state.document.sheets).every(id =>
    equalData(readSheetFilteredRows(state.document, id), state.calculation.visibility[id] ?? {})))
    return {status: "prepared" as const, state};
  return yield* planCalculatedState(state, {}, registry, limits, budget, true,
    {visibilityChanged: true, includeVolatile: false,
      ...(options.replaySeeds ? {replayEvaluations: state.calculation.formulaEvaluations} : {})});
}
