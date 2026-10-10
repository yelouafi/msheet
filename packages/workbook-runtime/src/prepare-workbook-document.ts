import {readEnvironmentNumeric} from "./formula-environment";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { CalculationLimitError, createComputationScopedBudget, type CalculationLimits } from "./model/calculation-limits";
import { readDocumentRecord } from "./model/document-record";
import { decodeDocumentAuthored, documentAuthoredFields } from "./decode-document-authored";
import { planReconstructDocumentResults } from "./reconstruct-document-results";
import { runPivotCalculationPlan, startPivotCalculationPlan } from "./internal/pivot-calculation-plan";
import type { WorkbookPreparationScheduler } from "./preparation-scheduler";
import type { WorkbookResultAgreement } from "./load-report";

/** One private loading transaction over unknown format-neutral data. No runtime,
 * history or subscriber exists until the entire document has been prepared.
 * Host-selected registry, limits and result agreement are never read from
 * persisted input.
 *
 * Calculation limits do not cap the document as a whole: decoding, catalogs,
 * ownership and agreement checks are bounded by the stored byte size. Each
 * formula (and each format read) is rebuilt as its own single computation under
 * the full per-command limits, so anything an edit admitted loads again. */
function* planWorkbookDocument(input: unknown, registry: FormulaFunctionRegistryReadView, limits: CalculationLimits,
  agreement: WorkbookResultAgreement) {
  const budget = createComputationScopedBudget(limits, {tolerateFormulaLimits: agreement === "recompute"});
  try {
    const {results, ...authored} = readDocumentRecord(input, [...Object.keys(documentAuthoredFields), "results"]);
    yield;
    const decoded = decodeDocumentAuthored(authored, budget, readEnvironmentNumeric(registry));
    yield;
    return yield* planReconstructDocumentResults(decoded, results, registry, limits, budget, agreement);
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected" as const, code: "calculationLimit", message: error.message};
    if (error instanceof TypeError) return {status: "rejected" as const, code: "invalidDocument", message: error.message};
    throw error;
  }
}

export function prepareWorkbookDocument(input: unknown, registry: FormulaFunctionRegistryReadView, limits: CalculationLimits,
  agreement: WorkbookResultAgreement = "strict") {
  return runPivotCalculationPlan(planWorkbookDocument(input, registry, limits, agreement));
}

/** Cooperative form of the same transaction. The host scheduler runs between
 * bounded steps; cancel() stops at the next step and nothing is ever produced
 * for the cancelled load (the result promise rejects). */
export function startWorkbookDocumentPreparation(input: unknown, registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits, schedule?: WorkbookPreparationScheduler, agreement: WorkbookResultAgreement = "strict") {
  return startPivotCalculationPlan(planWorkbookDocument(input, registry, limits, agreement), undefined, undefined, undefined, schedule);
}
