import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { decodeDocumentAxisMap } from "./document-sheet-geometry";

/** Filter exclusion is derived state, distinct from authored hidden rows. */
export function decodeDocumentFilteredRows(input: unknown,
  sheets: Readonly<Record<string, {readonly gridRows: number}>>, budget: CalculationBudget) {
  if (!input || typeof input !== "object" || Array.isArray(input)
    || ![null, Object.prototype].includes(Object.getPrototypeOf(input))) throw new TypeError("Invalid filtered-row catalog.");
  const fields = Object.getOwnPropertyDescriptors(input), keys = Reflect.ownKeys(fields), ids = Object.keys(sheets);
  budget.charge("maxMaterializedCells", keys.length + ids.length);
  if (keys.length !== ids.length) throw new TypeError("Filtered rows must cover every sheet.");
  const filtered: Record<string, Readonly<Record<number, boolean>>> = Object.create(null);
  for (const key of keys) {
    if (typeof key !== "string" || !Object.hasOwn(sheets, key) || !("value" in fields[key])) throw new TypeError("Invalid filtered-row sheet.");
    const rows = decodeDocumentAxisMap(fields[key].value, sheets[key].gridRows, "visibility", budget);
    for (const value of Object.values(rows)) {
      budget.charge("maxCellReads", 1);
      if (value !== true) throw new TypeError("Filtered-row records must denote excluded rows.");
    }
    filtered[key] = rows;
  }
  return ownData(filtered);
}
