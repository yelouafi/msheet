import {readEnvironmentNumeric} from "./formula-environment";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { CalculationLimitError, createLoadBudget, type CalculationLimits } from "./model/calculation-limits";
import { readDocumentRecord } from "./model/document-record";
import { planDecodeDocumentAuthored, documentAuthoredFields } from "./decode-document-authored";
import { planReconstructDocumentResults } from "./reconstruct-document-results";
import { runPivotCalculationPlan, startPivotCalculationPlan } from "./internal/pivot-calculation-plan";
import type { WorkbookPreparationScheduler } from "./preparation-scheduler";
import type { WorkbookResultAgreement } from "./load-report";

/** One private loading transaction over unknown format-neutral data. No runtime,
 * history or subscriber exists until the entire document has been prepared.
 * Host-selected registry, limits and result agreement are never read from
 * persisted input. Authored replay is an explicit runtime-load opt-in; full
 * document validation keeps its saved-result agreement contract.
 *
 * Calculation limits do not cap the document as a whole: decoding, catalogs,
 * ownership and agreement checks are bounded by the stored byte size. Each
 * formula (and each format read) is rebuilt as its own single computation under
 * the full per-command limits, so anything an edit admitted loads again. */
export function* planWorkbookDocument(input: unknown, registry: FormulaFunctionRegistryReadView, limits: CalculationLimits,
  agreement: WorkbookResultAgreement, allowRecalculationInput: boolean, onProgress?: (phase: string) => void) {
  const budget = createLoadBudget(limits);
  try {
    const replay = allowRecalculationInput && !!input && typeof input === "object" && Object.getOwnPropertyDescriptor(input, "kind")?.value === "authored-recalculation";
    const value = readDocumentRecord(input, replay ? ["kind", "authored", "replay"] : [...Object.keys(documentAuthoredFields), "results"]);
    const {results, ...authored} = value;
    onProgress?.("decodeAuthored"); yield;
    const decoded = yield* planDecodeDocumentAuthored(replay ? value.authored : authored, budget, readEnvironmentNumeric(registry), undefined, replay);
    onProgress?.("reconstructResults"); yield;
    return yield* planReconstructDocumentResults(decoded, replay ? value.replay : results, registry, limits, budget, agreement, replay, onProgress);
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected" as const, code: "calculationLimit", message: error.message};
    if (error instanceof TypeError) return {status: "rejected" as const, code: "invalidDocument", message: error.message};
    throw error;
  }
}

export function prepareWorkbookDocument(input: unknown, registry: FormulaFunctionRegistryReadView, limits: CalculationLimits,
  agreement: WorkbookResultAgreement = "strict", allowRecalculationInput = false) {
  return runPivotCalculationPlan(planWorkbookDocument(input, registry, limits, agreement, allowRecalculationInput));
}

/** Cooperative form of the same transaction. The host scheduler runs between
 * bounded steps; cancel() stops at the next step and nothing is ever produced
 * for the cancelled load (the result promise rejects). */
export function startWorkbookDocumentPreparation(input: unknown, registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits, schedule?: WorkbookPreparationScheduler, agreement: WorkbookResultAgreement = "strict", allowRecalculationInput = false) {
  return startPivotCalculationPlan(planWorkbookDocument(input, registry, limits, agreement, allowRecalculationInput), undefined, undefined, undefined, schedule);
}
