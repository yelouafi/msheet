import {readEnvironmentNumeric} from "./formula-environment";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { CalculationLimitError, createCalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import { readDocumentRecord } from "./model/document-record";
import { decodeDocumentAuthored, documentAuthoredFields } from "./decode-document-authored";
import { reconstructDocumentResults } from "./reconstruct-document-results";

/** One private loading transaction over unknown format-neutral data. No runtime,
 * history or subscriber exists until the entire document has been prepared.
 * Host-selected registry and limits are never read from persisted input. */
export function prepareWorkbookDocument(input: unknown, registry: FormulaFunctionRegistryReadView, limits: CalculationLimits) {
  const budget = createCalculationBudget(limits);
  try {
    const {results, ...authored} = readDocumentRecord(input, [...Object.keys(documentAuthoredFields), "results"]);
    const decoded = decodeDocumentAuthored(authored, budget, readEnvironmentNumeric(registry));
    return reconstructDocumentResults(decoded, results, registry, limits, budget);
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected" as const, code: "calculationLimit", message: error.message};
    if (error instanceof TypeError) return {status: "rejected" as const, code: "invalidDocument", message: error.message};
    throw error;
  }
}
