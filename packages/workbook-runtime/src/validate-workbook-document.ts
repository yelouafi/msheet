import {numberBackend} from "@msheet/core/numeric";
import type {WorkbookLoadOptions} from "./WorkbookRuntime";
import {createFormulaEnvironment} from "./formula-environment";
import {prepareWorkbookDocument} from "./prepare-workbook-document";
import {exportWorkbookDocument} from "./export-workbook-document";
import {ownData} from "./internal/owned-data";
import {CalculationLimitError, createCalculationBudget, resolveCalculationLimits} from "./model/calculation-limits";

/** Validate and own a canonical document without creating mutation, history or
 * subscription capabilities. Uses the same semantic preparation as loading. */
export function validateWorkbookDocument(input: unknown,
  options: Pick<WorkbookLoadOptions, "calculationLimits" | "formulaFunctionPacks" | "numericBackend"> = {}) {
  const limits = resolveCalculationLimits(options.calculationLimits);
  const registry = createFormulaEnvironment(options.formulaFunctionPacks ?? [], options.numericBackend ?? numberBackend);
  const prepared = prepareWorkbookDocument(input, registry, limits);
  if (prepared.status === "rejected") return prepared;
  if (prepared.status !== "prepared") throw new Error("Document validation did not produce a complete state.");
  try {
    return {status: "validated" as const, document: exportWorkbookDocument(ownData(prepared.state), createCalculationBudget(limits))};
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected" as const, code: "calculationLimit", message: error.message};
    throw error;
  }
}
