import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { type Immutable } from "./internal/owned-data";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import { planDocumentFormulaCalculation } from "./prepare-document-formula-calculation";
import { runPivotCalculationPlan } from "./internal/pivot-calculation-plan";
import { validateDocumentResultAgreement } from "./features/document-result-agreement";
import { prepareCandidatePivotOrder } from "./prepare-pivot-order";

/** Bootstrap from authored cells, not serialized programs/indexes. The caller
 * supplies validated retained formula inputs, Pivot outputs and visibility.
 * Saved results must agree; whole-workbook invariants remain caller checks. */
export function reconstructDocumentFormulas(...args: Parameters<typeof planReconstructDocumentFormulas>) {
  return runPivotCalculationPlan(planReconstructDocumentFormulas(...args));
}

export function* planReconstructDocumentFormulas(candidate: Immutable<WorkbookState>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget) {
  const prepared = yield* planDocumentFormulaCalculation(candidate, registry, limits, budget, candidate.calculation.formulaEvaluations);
  if (prepared.status !== "prepared") return prepared;
  for (const id of Object.keys(candidate.calculation.cells)) {
    if (!Object.hasOwn(candidate.document.sheets, id)) throw new TypeError("Saved calculation references a missing sheet.");
  }
  for (const [id, sheet] of Object.entries(candidate.document.sheets)) {
    yield;
    const rebuilt = prepared.state.document.sheets[id];
    if (rebuilt.gridRows !== sheet.gridRows || rebuilt.gridCols !== sheet.gridCols) throw new TypeError("Reconstructed calculation exceeds the saved grid.");
    validateDocumentResultAgreement(sheet.cells, candidate.calculation.cells[id] ?? null, prepared.state.calculation.cells[id] ?? null, budget);
  }
  const automatic = Object.values(candidate.document.pivotTables)
    .filter(owner => candidate.document.pivotSources[owner.sourceId]?.refreshPolicy === "onSourceChange")
    .map(owner => owner.id);
  const order = prepareCandidatePivotOrder(prepared.state, automatic, budget);
  if (order.status === "rejected") throw new TypeError(order.message);
  return prepared;
}
