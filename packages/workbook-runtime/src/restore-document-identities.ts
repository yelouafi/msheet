import { ownData, type Immutable } from "./internal/owned-data";
import type { AuthoredWorkbook, CalculatedPivot, WorkbookState } from "./model/workbook";
import type { CalculationBudget } from "./model/calculation-limits";

/** Derive allocator cursors from validated durable owners and retained captures.
 * Canonical generated IDs reserve their numeric suffix; arbitrary imported IDs
 * stay unchanged. MAX_SAFE_INTEGER is an exhausted cursor, never a generated ID
 * or a cursor wrapped to one. Reserved suffixes at or above it reject loading. */
export function restoreDocumentIdentities(document: Immutable<AuthoredWorkbook>,
  pivots: Readonly<Record<string, Immutable<CalculatedPivot>>>, nextBorderOrder: number, budget: CalculationBudget) {
  if (!Number.isSafeInteger(nextBorderOrder) || nextBorderOrder < 1) throw new TypeError("Invalid restored border cursor.");
  const result: WorkbookState["identities"] = {nextSheet: 1, nextTable: 1, nextTableColumn: 1, nextPivotField: 1, nextRule: 1,
    nextObject: 1, nextPivot: 1, nextBorderOrder};
  type Cursor = Exclude<keyof typeof result, "nextBorderOrder">;
  function reserve(id: string, prefix: string, cursor: Cursor) {
    budget.charge("maxCellReads", 1 + id.length);
    if (!id.startsWith(prefix)) return;
    const suffix = id.slice(prefix.length);
    if (!/^[1-9][0-9]*$/.test(suffix)) return;
    const value = Number(suffix);
    if (!Number.isSafeInteger(value) || value === Number.MAX_SAFE_INTEGER) throw new TypeError("Unsafe generated document identity.");
    result[cursor] = Math.max(result[cursor], value >= Number.MAX_SAFE_INTEGER - 1 ? Number.MAX_SAFE_INTEGER : value + 1);
  }
  function source(source: Immutable<CalculatedPivot>["sourceSnapshot"]["source"]) {
    reserve(source.id, "pivot-source-", "nextPivot");
    if (source.kind === "range") for (const id of source.fieldIds) reserve(id, "pivot-field-", "nextPivotField");
    if (source.kind === "region") for (const field of source.fields) reserve(field.id, "pivot-field-", "nextPivotField");
    if (source.kind === "table") reserve(source.tableId, "table-", "nextTable");
    else reserve(source.sheetId, "sheet-", "nextSheet");
  }
  for (const sheet of Object.values(document.sheets)) {
    reserve(sheet.id, "sheet-", "nextSheet");
    for (const groups of [sheet.rowGroups, sheet.columnGroups]) for (const group of groups ?? []) reserve(group.id, "outline-", "nextObject");
    for (const rule of [...(sheet.conditionalFormats ?? []), ...(sheet.dataValidationRules ?? [])]) reserve(rule.id, "rule-", "nextRule");
  }
  for (const table of Object.values(document.tables)) {
    reserve(table.id, "table-", "nextTable");
    for (const column of table.columns) reserve(column.id, "column-", "nextTableColumn");
  }
  for (const object of Object.values(document.sheetObjects)) {
    reserve(object.id, "object-", "nextObject");
    reserve(object.id, "sheet-object-", "nextObject");
  }
  for (const pivot of Object.values(document.pivotTables)) reserve(pivot.id, "pivot-", "nextPivot");
  for (const item of Object.values(document.pivotSources)) source(item);
  for (const pivot of Object.values(pivots)) {
    source(pivot.sourceSnapshot.source);
    reserve(pivot.sourceSnapshot.sheetId, "sheet-", "nextSheet");
    for (const field of pivot.sourceSnapshot.fields) {
      reserve(field.id, "column-", "nextTableColumn");
      reserve(field.id, "pivot-field-", "nextPivotField");
    }
  }
  return ownData(result);
}
