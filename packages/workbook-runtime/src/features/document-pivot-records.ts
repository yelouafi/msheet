import type { CellRange } from "@msheet/core/types";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord } from "../model/document-record";
import { decodeDocumentValue } from "../model/document-value";
import type { StoredValue } from "../model/value";

/** Captured Pivot records are dense by schema and source row, even when worksheet
 * storage is sparse. Missing fields must not silently become blank on reload. */
export function decodeDocumentPivotRecords(recordsInput: unknown, rowsInput: unknown, fieldIds: readonly string[], dataRange: Immutable<CellRange> | null, budget: CalculationBudget) {
  if (!Array.isArray(recordsInput) || !Array.isArray(rowsInput) || !fieldIds.length || new Set(fieldIds).size !== fieldIds.length
    || fieldIds.some(id => typeof id !== "string" || !id.length)) throw new TypeError("Invalid captured Pivot record schema.");
  const count = dataRange === null ? 0 : dataRange.end.row - dataRange.start.row + 1;
  if (!Number.isSafeInteger(count) || count < 0 || recordsInput.length !== count || rowsInput.length !== count) throw new TypeError("Pivot records do not match their captured source rows.");
  const size = count * fieldIds.length;
  if (!Number.isSafeInteger(size)) throw new TypeError("Captured Pivot records exceed addressable size.");
  budget.charge("maxMaterializedCells", count * 2 + size);
  const sourceRows: number[] = [], records: Record<string, Immutable<StoredValue>>[] = [];
  for (let index = 0; index < count; index++) {
    const row = Object.getOwnPropertyDescriptor(rowsInput, String(index)), item = Object.getOwnPropertyDescriptor(recordsInput, String(index));
    if (!row || !("value" in row) || row.value !== dataRange!.start.row + index || !item || !("value" in item)) throw new TypeError("Invalid captured Pivot row entry.");
    sourceRows.push(row.value);
    const input = readDocumentRecord(item.value, fieldIds), output: Record<string, Immutable<StoredValue>> = Object.create(null);
    for (const id of fieldIds) {
      budget.charge("maxCellReads", 1);
      if (!Object.hasOwn(input, id)) throw new TypeError("Captured Pivot record is missing a schema field.");
      output[id] = decodeDocumentValue(input[id]);
    }
    records.push(output);
  }
  return ownData({records, sourceRows});
}
