import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import { normalizePivotDefinition, validatePivotDefinition, PivotComputationError,
  type PivotDefinition, type PivotSourceField } from "@msheet/pivot";
import type { Immutable } from "../internal/owned-data";
import type { StoredDomain } from "../model/value";
import { restoreDomainData, storeDomainData } from "../model/domain-data";

/** Validate authoring data before normalization can replace unsupported options
 * with defaults. No source query, workbook state or publication authority. */
export function preparePivotDefinition(fields: Immutable<StoredDomain<readonly PivotSourceField[]>>, input: Immutable<StoredDomain<PivotDefinition>>, numericBackend: NumericBackend = numberBackend) {
  try {
    const authored = restoreDomainData<PivotDefinition>(input);
    if (!authored || typeof authored !== "object" || Array.isArray(authored)
      || ![authored.rowFieldIds, authored.columnFieldIds, authored.filters, authored.measures].every(Array.isArray))
      return {status: "rejected" as const, code: "invalidDefinition", message: "Pivot axes, filters and measures must be arrays."};
    validatePivotDefinition(restoreDomainData<readonly PivotSourceField[]>(fields), authored, numericBackend);
    return {status: "prepared" as const, definition: storeDomainData(normalizePivotDefinition(authored))};
  } catch (error) {
    if (error instanceof PivotComputationError) return {status: "rejected" as const, code: error.code, message: error.message};
    if (error instanceof TypeError || error instanceof RangeError) return {status: "rejected" as const, code: "invalidDefinition", message: "Invalid PivotTable definition shape."};
    throw error;
  }
}
