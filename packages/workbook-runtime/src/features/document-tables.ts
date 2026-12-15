import { isSpreadsheetTableHeaderRowVisible, isValidSpreadsheetTableName, normalizeSpreadsheetTableNameKey } from "@msheet/core/tables";
import type { CellRange, SpreadsheetTableStyleOptions } from "@msheet/core/types";
import type { AuthoredTable as SpreadsheetTable } from "../model/workbook";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord as record } from "../model/document-record";
import { decodeDocumentTableColumns } from "./document-table-columns";
import { decodeDocumentFilters } from "./document-filters";

const styleFields = {showHeaderRow: true, showFilterButtons: true, bandedRows: true, bandedColumns: true, firstColumn: true, lastColumn: true} satisfies Record<keyof SpreadsheetTableStyleOptions, true>;

/** Decode table owners against known sheets/names. Generated Pivot placements,
 * spills and materialized header/formula/total content are checked separately. */
export function decodeDocumentTables(input: unknown,
  sheets: Readonly<Record<string, {readonly gridRows: number; readonly gridCols: number; readonly merges: Readonly<Record<string, Immutable<CellRange>>>}>>,
  definedNames: readonly string[], budget: CalculationBudget) {
  if (!input || typeof input !== "object" || Array.isArray(input) || ![null, Object.prototype].includes(Object.getPrototypeOf(input))) throw new TypeError("Invalid document table catalog.");
  const fields = Object.getOwnPropertyDescriptors(input), keys = Reflect.ownKeys(fields);
  budget.charge("maxMaterializedCells", keys.length + definedNames.length);
  const occupied = new Set(definedNames.map(normalizeSpreadsheetTableNameKey));
  const tables: Record<string, Immutable<SpreadsheetTable>> = Object.create(null);
  const placements = new Map<string, Immutable<CellRange>[]>(), merges = new Map<string, Immutable<CellRange>[]>();
  for (const key of keys) {
    if (typeof key !== "string" || !key.trim() || !("value" in fields[key])) throw new TypeError("Invalid document table entry.");
    const value = record(fields[key].value, ["id", "name", "sheetId", "range", "hasHeaders", "showTotals", "style", "columns", "filter"]);
    if (value.id !== key || typeof value.name !== "string" || !isValidSpreadsheetTableName(value.name)
      || occupied.has(normalizeSpreadsheetTableNameKey(value.name)) || typeof value.sheetId !== "string" || !Object.hasOwn(sheets, value.sheetId)) throw new TypeError("Invalid or conflicting document table identity.");
    occupied.add(normalizeSpreadsheetTableNameKey(value.name));
    const sheet = sheets[value.sheetId], grid = {rows: sheet.gridRows, cols: sheet.gridCols};
    const coord = (input: unknown) => {
      const value = record(input, ["row", "col"]);
      if (typeof value.row !== "number" || !Number.isSafeInteger(value.row) || value.row < 0 || value.row >= grid.rows
        || typeof value.col !== "number" || !Number.isSafeInteger(value.col) || value.col < 0 || value.col >= grid.cols) throw new TypeError("Invalid document table coordinate.");
      return {row: value.row, col: value.col};
    };
    const bounds = record(value.range, ["start", "end"]), range = {start: coord(bounds.start), end: coord(bounds.end)};
    if (range.start.row > range.end.row || range.start.col > range.end.col || typeof value.hasHeaders !== "boolean"
      || value.showTotals !== undefined && typeof value.showTotals !== "boolean"
      || value.hasHeaders && value.showTotals && range.start.row === range.end.row) throw new TypeError("Invalid document table geometry or row flags.");
    let style: SpreadsheetTableStyleOptions | undefined;
    if (value.style !== undefined) {
      const input = record(value.style, Object.keys(styleFields));
      style = {} as SpreadsheetTableStyleOptions;
      for (const key of Object.keys(styleFields) as (keyof SpreadsheetTableStyleOptions)[]) {
        if (typeof input[key] !== "boolean") throw new TypeError("Invalid table style flag.");
        style[key] = input[key];
      }
    }
    const columns = decodeDocumentTableColumns(value.columns, range.end.col - range.start.col + 1,
      {firstRow: range.start.row + (value.hasHeaders ? 1 : 0), lastRow: range.end.row - (value.showTotals ? 1 : 0)}, budget);
    let filter: Immutable<NonNullable<SpreadsheetTable["filter"]>> | undefined;
    if (value.filter !== undefined) {
      const input = record(value.filter, ["criteria", "sort", "hiddenRows"]);
      const decoded = decodeDocumentFilters({table: {range, criteria: input.criteria, hasHeaders: value.hasHeaders, hasTotals: value.showTotals ?? false, ...(input.hiddenRows === undefined ? {} : {hiddenRows: input.hiddenRows}),
        ...(input.sort === undefined ? {} : {sort: input.sort})}}, grid, budget).table;
      if (!isSpreadsheetTableHeaderRowVisible({hasHeaders: value.hasHeaders, style}) && Object.keys(decoded.hiddenRows).length)
        throw new TypeError("Invalid filter visibility snapshot with hidden table header.");
      filter = {criteria: decoded.criteria, hiddenRows: decoded.hiddenRows, ...(decoded.sort === undefined ? {} : {sort: decoded.sort})};
    }
    const intersects = (other: Immutable<CellRange>) => {
      budget.charge("maxDependencyEdges", 1);
      return range.start.row <= other.end.row && range.end.row >= other.start.row && range.start.col <= other.end.col && range.end.col >= other.start.col;
    };
    const previous = placements.get(value.sheetId) ?? [];
    for (const other of previous) if (intersects(other)) throw new TypeError("Document tables overlap.");
    let sheetMerges = merges.get(value.sheetId);
    if (!sheetMerges) {
      sheetMerges = Object.values(sheet.merges);
      budget.charge("maxMaterializedCells", sheetMerges.length);
      merges.set(value.sheetId, sheetMerges);
    }
    for (const merge of sheetMerges) if (intersects(merge)) throw new TypeError("Document table overlaps a merge.");
    previous.push(range); placements.set(value.sheetId, previous);
    tables[key] = ownData({id: key, name: value.name, sheetId: value.sheetId, range, hasHeaders: value.hasHeaders, columns,
      ...(value.showTotals === undefined ? {} : {showTotals: value.showTotals}), ...(style === undefined ? {} : {style}), ...(filter === undefined ? {} : {filter})});
  }
  return ownData(tables);
}
