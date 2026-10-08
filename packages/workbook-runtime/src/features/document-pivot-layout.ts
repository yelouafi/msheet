import type { PivotTabularLayout } from "@msheet/pivot";
import { ownData, type Immutable } from "../internal/owned-data";
import type { StoredDomain } from "../model/value";
import type { CalculationBudget } from "../model/calculation-limits";
import { validateDocumentDerivedData } from "../model/document-derived-data";

/** Only independently derived presentation survives loading. */
export function decodeDocumentPivotLayout(input: unknown, expected: Immutable<StoredDomain<PivotTabularLayout>>, budget: CalculationBudget) {
  validateDocumentDerivedData(input, expected, budget);
  return ownData(expected);
}
