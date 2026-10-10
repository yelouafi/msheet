import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { ownData, type Immutable } from "./internal/owned-data";
import type { WorkbookState } from "./model/workbook";
import { isolateComputation, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import { runPivotCalculationPlan } from "./internal/pivot-calculation-plan";
import { validateDocumentDerivedData } from "./model/document-derived-data";
import { planFilterVisibility } from "./features/filter-visibility";
import { createCandidateFormatReader } from "./create-candidate-format-reader";

/** Verify the saved visibility fixed point against reconstructed values and
 * effective formatting. No refresh, settling, clock sampling or publication.
 * Yields between worksheets so a host can keep a large load cooperative. */
export function reconstructDocumentVisibility(...args: Parameters<typeof planReconstructDocumentVisibility>) {
  return runPivotCalculationPlan(planReconstructDocumentVisibility(...args));
}

export function* planReconstructDocumentVisibility(candidate: Immutable<WorkbookState>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget) {
  const tables = Object.values(candidate.document.tables);
  budget.charge("maxMaterializedCells", tables.length);
  const filteredRows: Record<string, Readonly<Record<number, boolean>>> = Object.create(null);
  let formats: ReturnType<typeof createCandidateFormatReader> | undefined;
  for (const [id, sheet] of Object.entries(candidate.document.sheets)) {
    yield;
    const rebuilt = yield* planFilterVisibility({sheet, tables, calculated: candidate.calculation.cells[id] ?? null,
      generated: candidate.calculation.generated[id], previous: {}, readEffectiveFormat: (row, col) => {
        formats ??= createCandidateFormatReader(candidate, registry, new Date(candidate.evaluation.time), budget, limits);
        return isolateComputation(budget, () => formats!.read(id, {row, col}).format);
      }}, budget);
    validateDocumentDerivedData(candidate.calculation.filteredRows[id], rebuilt, budget);
    filteredRows[id] = rebuilt;
  }
  return ownData(filteredRows);
}
