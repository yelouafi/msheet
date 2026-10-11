import {createWorkbookFormulaEnvironment} from "./captured-formula-function-packs";
import type {WorkbookLoadOptions} from "./WorkbookRuntime";
import {prepareWorkbookDocument} from "./prepare-workbook-document";
import {exportWorkbookDocument} from "./export-workbook-document";
import {ownData} from "./internal/owned-data";
import {describeLoadDisagreement} from "./load-report";
import {createUnmeteredBudget, resolveCalculationLimits} from "./model/calculation-limits";

/** Validate and own a canonical document without creating mutation, history or
 * subscription capabilities. Uses the same semantic preparation as loading. */
export function validateWorkbookDocument(input: unknown,
  options: Pick<WorkbookLoadOptions, "calculationLimits" | "formulaFunctionPacks" | "capturedFormulaFunctionPacks" | "numericBackend" | "resultAgreement"> & {
    /** Validate a published document: its results must match recalculation exactly, except that a formula over a
     * calculation limit may already be recorded as #CALC!. Overrides resultAgreement; never persisted. */
    readonly acceptRecordedResourceErrors?: boolean;
  } = {}) {
  const limits = resolveCalculationLimits(options.calculationLimits);
  const registry = createWorkbookFormulaEnvironment(options);
  const prepared = prepareWorkbookDocument(input, registry, limits,
    options.acceptRecordedResourceErrors ? "recompute" : options.resultAgreement);
  if (prepared.status === "rejected") return prepared;
  if (prepared.status !== "prepared") throw new Error("Document validation did not produce a complete state.");
  if (options.acceptRecordedResourceErrors) {
    const disagreement = describeLoadDisagreement({...prepared.report, resourceErrors: 0});
    if (disagreement) return {status: "rejected" as const, code: "invalidDocument", message: disagreement};
  }
  return {status: "validated" as const, document: exportWorkbookDocument(ownData(prepared.state), createUnmeteredBudget())};
}
