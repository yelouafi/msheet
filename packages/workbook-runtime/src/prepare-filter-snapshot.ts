import {ensureVisibilityCalculated} from "./ensure-visibility-calculated";
import {ownData} from "./internal/owned-data";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {createCandidateFormatReader} from "./create-candidate-format-reader";
import {prepareFilterVisibility} from "./features/filter-visibility";
import type {Immutable} from "./internal/owned-data";
import {isolateComputation, type CalculationBudget, type CalculationLimits} from "./model/calculation-limits";
import {concreteEffectiveFormat} from "./model/resolved-format";
import type {AuthoredRangeFilter, AuthoredTable, WorkbookState} from "./model/workbook";

/** Evaluate only the commanded owner using the candidate's current calculated
 * values. Formatting reads retain independent computation budgets. */
export function* prepareFilterSnapshot(state: Immutable<WorkbookState>, sheetId: string,
  region: {range: Immutable<AuthoredRangeFilter>} | {table: Immutable<AuthoredTable>},
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget) {
  const calculated = yield* ensureVisibilityCalculated(state, registry, limits, budget);
  if (calculated.status !== "prepared") return calculated;
  state = ownData(calculated.state);
  let formats: ReturnType<typeof createCandidateFormatReader> | undefined;
  const sheet = state.document.sheets[sheetId];
  const hiddenRows = prepareFilterVisibility({sheet: {...sheet, filters: "range" in region ? {region: region.range} : {}},
    tables: "table" in region ? [region.table] : [], calculated: state.calculation.cells[sheetId] ?? null,
    generated: state.calculation.generated[sheetId], previous: {},
    readEffectiveFormat: (row, col) => {
      formats ??= createCandidateFormatReader(state, registry, budget, limits, true);
      return isolateComputation(budget, () => concreteEffectiveFormat(formats!.read(sheetId, {row, col})));
    }}, budget);
  return {status: "prepared" as const, state, hiddenRows};
}
