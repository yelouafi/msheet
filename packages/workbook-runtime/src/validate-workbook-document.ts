import {createWorkbookFormulaEnvironment} from "./captured-formula-function-packs";
import type {WorkbookLoadOptions} from "./WorkbookRuntime";
import {prepareWorkbookDocument} from "./prepare-workbook-document";
import {exportWorkbookDocument} from "./export-workbook-document";
import {ownData} from "./internal/owned-data";
import {createUnmeteredBudget, resolveCalculationLimits} from "./model/calculation-limits";
import {createWorkbookDocumentReader} from "./workbook-document-reader";

/** Validate and own a canonical document without creating mutation, history or
 * subscription capabilities. Uses the same semantic preparation as loading. */
export function validateWorkbookDocument(input: unknown,
  options: DocumentValidationOptions = {}) {
  return validateDocument(input, options, state => exportWorkbookDocument(state, createUnmeteredBudget()));
}

type DocumentValidationOptions = Pick<WorkbookLoadOptions, "calculationLimits" | "formulaFunctionPacks" | "capturedFormulaFunctionPacks" | "numericBackend" | "resultAgreement">;

/** Identical complete semantic validation, projected as reusable records for
 * adapters. This narrow entry never constructs a runtime or publication API. */
export function validateWorkbookDocumentReader(input: unknown, options: DocumentValidationOptions = {}) {
  return validateDocument(input, options, createWorkbookDocumentReader);
}

function validateDocument<T>(input: unknown, options: DocumentValidationOptions,
  project: (state: Parameters<typeof createWorkbookDocumentReader>[0]) => T) {
  const limits = resolveCalculationLimits(options.calculationLimits);
  const registry = createWorkbookFormulaEnvironment(options);
  const prepared = prepareWorkbookDocument(input, registry, limits, options.resultAgreement);
  if (prepared.status === "rejected") return prepared;
  if (prepared.status !== "prepared") throw new Error("Document validation did not produce a complete state.");
  return {status: "validated" as const, document: project(ownData(prepared.state))};
}

// Export-only hosts can recognize committed documents without importing the runtime facade.
export {isCommittedWorkbookDocument} from "./internal/committed-document";
