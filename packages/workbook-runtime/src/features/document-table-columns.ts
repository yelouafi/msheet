import type { SpreadsheetTableColumnTotal, SpreadsheetTableTotalFunction } from "@msheet/core/types";
import type { AuthoredTable } from "../model/workbook";
import type { Immutable } from "../internal/owned-data";
import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord as record } from "../model/document-record";
import { decodeDocumentContent } from "../model/document-content";

function formula(input: unknown): string {
  if (typeof input !== "string" || !input.startsWith("=") || !input.slice(1).trim()) throw new TypeError("Invalid persisted table formula.");
  return input;
}

/** Column IDs are table-local stable identities; index is the zero-based position.
 * Overrides use absolute worksheet rows in the already-validated table body. */
export function decodeDocumentTableColumns(input: unknown, width: number, body: {readonly firstRow: number; readonly lastRow: number}, budget: CalculationBudget) {
  if (!Number.isSafeInteger(width) || width < 1 || !Array.isArray(input) || input.length !== width
    || !Number.isSafeInteger(body.firstRow) || !Number.isSafeInteger(body.lastRow) || body.firstRow < 0 || body.lastRow < -1) throw new TypeError("Invalid table column geometry.");
  budget.charge("maxMaterializedCells", input.length);
  const ids = new Set<string>(), names = new Set<string>(), columns: Immutable<AuthoredTable["columns"][number]>[] = [];
  for (let index = 0; index < input.length; index++) {
    const entry = Object.getOwnPropertyDescriptor(input, String(index));
    if (!entry || !("value" in entry)) throw new TypeError("Invalid table column entry.");
    const value = record(entry.value, ["id", "name", "index", "calculatedFormula", "calculatedFormulaOverrides", "total", "totalOverride"]);
    if (typeof value.id !== "string" || !value.id.trim() || ids.has(value.id) || typeof value.name !== "string" || !value.name.trim()
      || names.has(value.name.trim().toUpperCase()) || value.index !== index) throw new TypeError("Invalid table column identity, name or index.");
    ids.add(value.id); names.add(value.name.trim().toUpperCase());
    const calculatedFormula = value.calculatedFormula === undefined ? undefined : formula(value.calculatedFormula);
    let overrides: Record<number, true> | undefined;
    if (value.calculatedFormulaOverrides !== undefined) {
      const input = value.calculatedFormulaOverrides;
      if (!input || typeof input !== "object" || Array.isArray(input) || ![null, Object.prototype].includes(Object.getPrototypeOf(input))) throw new TypeError("Invalid calculated-column override map.");
      const fields = Object.getOwnPropertyDescriptors(input), keys = Reflect.ownKeys(fields);
      budget.charge("maxMaterializedCells", keys.length);
      overrides = Object.create(null) as Record<number, true>;
      for (const key of keys) {
        if (typeof key !== "string" || !("value" in fields[key]) || fields[key].value !== true) throw new TypeError("Invalid calculated-column override.");
        const row = Number(key);
        if (!Number.isSafeInteger(row) || String(row) !== key || row < body.firstRow || row > body.lastRow || calculatedFormula === undefined) throw new TypeError("Calculated-column override is outside its formula body.");
        overrides[row] = true;
      }
    }
    let total: SpreadsheetTableColumnTotal | undefined;
    if (value.total !== undefined) {
      const input = record(value.total, ["function", "customFormula"]);
      if (typeof input.function !== "string" || !["none", "sum", "average", "count", "countNums", "min", "max", "stdDev", "var"].includes(input.function)) throw new TypeError("Invalid table total function.");
      total = {function: input.function as SpreadsheetTableTotalFunction,
        ...(input.customFormula === undefined ? {} : {customFormula: formula(input.customFormula)})};
    }
    columns.push({id: value.id, name: value.name, index,
      ...(calculatedFormula === undefined ? {} : {calculatedFormula}),
      ...(overrides === undefined ? {} : {calculatedFormulaOverrides: overrides}), ...(total === undefined ? {} : {total}),
      ...(value.totalOverride === undefined ? {} : {totalOverride: decodeDocumentContent(value.totalOverride, budget)})});
  }
  return ownData(columns);
}
