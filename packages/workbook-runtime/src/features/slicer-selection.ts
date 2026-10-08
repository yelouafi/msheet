import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import { createPivotCellValueKey } from "@msheet/pivot";
import { decodeDocumentValue } from "../model/document-value";
import { restoreValue, type StoredValue } from "../model/value";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Null clears filtering; an empty value list deliberately includes nothing.
 * Value identities, not captions, deduplicate the owned selection. */
export function prepareSlicerSelection(input: unknown, budget: CalculationBudget, numericBackend: NumericBackend = numberBackend) {
  if (input === null) return null;
  if (!Array.isArray(input)) throw new TypeError("Expected slicer values or null.");
  budget.charge("maxMaterializedCells", input.length * 2);
  const items: Immutable<StoredValue>[] = [], keys: string[] = [], seen = new Set<string>();
  for (const value of input) {
    budget.charge("maxCellReads", 1 + (typeof value === "string" ? value.length : 0));
    const item = decodeDocumentValue(value), key = createPivotCellValueKey(restoreValue(item), numericBackend);
    if (seen.has(key)) continue;
    seen.add(key); keys.push(key); items.push(item);
  }
  return ownData({items, keys});
}
