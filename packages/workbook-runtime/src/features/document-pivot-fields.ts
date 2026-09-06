import type { PivotSourceFieldKind, ResolvedPivotSourceField } from "@msheet/pivot";
import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord as record } from "../model/document-record";

/** Captured source fields precede grouping. Derived grouping metadata belongs
 * to calculation output, not the retained original source schema. */
export function decodeDocumentPivotFields(input: unknown, columnCount: number, budget: CalculationBudget) {
  if (!Number.isSafeInteger(columnCount) || columnCount < 1 || !Array.isArray(input) || !input.length) throw new TypeError("Invalid retained Pivot field schema.");
  budget.charge("maxMaterializedCells", input.length);
  const fields: ResolvedPivotSourceField[] = [], ids = new Set<string>(), names = new Set<string>(), columns = new Set<number>();
  for (let index = 0; index < input.length; index++) {
    const entry = Object.getOwnPropertyDescriptor(input, String(index));
    if (!entry || !("value" in entry)) throw new TypeError("Invalid retained Pivot field entry.");
    const value = record(entry.value, ["id", "name", "kind", "sourceColumn", "displayFormat"]);
    if (typeof value.id !== "string" || !value.id.length || ids.has(value.id) || typeof value.name !== "string" || !value.name.trim()
      || names.has(value.name.trim().toUpperCase()) || typeof value.sourceColumn !== "number" || !Number.isSafeInteger(value.sourceColumn)
      || value.sourceColumn < 0 || value.sourceColumn >= columnCount || columns.has(value.sourceColumn)
      || typeof value.kind !== "string" || !["blank", "boolean", "date", "date-time", "mixed", "number", "text", "time"].includes(value.kind)
      || value.displayFormat !== undefined && typeof value.displayFormat !== "string") throw new TypeError("Invalid retained Pivot field identity, type or column.");
    ids.add(value.id); names.add(value.name.trim().toUpperCase()); columns.add(value.sourceColumn);
    fields.push({id: value.id, name: value.name, sourceColumn: value.sourceColumn, kind: value.kind as PivotSourceFieldKind,
      ...(typeof value.displayFormat === "string" ? {displayFormat: value.displayFormat} : {})});
  }
  return ownData(fields);
}
