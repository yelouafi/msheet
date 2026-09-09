import {ownData} from "@msheet/core/owned-data";
import type {WorkbookDocumentSheet, WorkbookDocumentResultCell} from "@msheet/workbook-runtime";
import {NativeWorkbookFormatError} from "./native-envelope";
import {mapLegacyNativeCell} from "./legacy-native-cell";
import {mapLegacyNativeBorders} from "./legacy-native-borders";
import {mapLegacyNativeValidation} from "./legacy-native-validation";

const fields = new Set(["id", "name", "visibility", "showGridlines", "tabColor", "gridRows", "gridCols", "cells", "borderEdges", "merges", "columnWidths", "rowHeights", "hiddenColumns", "hiddenRows", "filteredRows", "rowGroups", "columnGroups", "frozenRows", "frozenColumns", "filters", "conditionalFormats", "dataValidationRules", "printSettings", "protection"]);

/** Private migration stage. Preserve every worksheet owner for subsequent
 * runtime validation; only encoding and authored/result separation change here. */
export function mapLegacyNativeSheet(input: unknown, defaults: {rows: number; cols: number}, maxCells: number) {
  const fail = (message: string): never => {throw new NativeWorkbookFormatError("invalid-document", message);};
  if (![defaults.rows, defaults.cols, maxCells].every(value => Number.isSafeInteger(value) && value > 0)) return fail("Invalid legacy migration limits.");
  const value = ownData(input);
  if (!value || typeof value !== "object" || Array.isArray(value)) return fail("Invalid legacy worksheet.");
  const sheet = value as Record<string, unknown>;
  if (Object.keys(sheet).some(key => !fields.has(key))) return fail("Unknown legacy worksheet field.");
  const rows = sheet.gridRows === undefined ? defaults.rows : sheet.gridRows, cols = sheet.gridCols === undefined ? defaults.cols : sheet.gridCols;
  if (typeof rows !== "number" || typeof cols !== "number" || ![rows, cols].every(value => Number.isSafeInteger(value) && value > 0)) return fail("Invalid legacy worksheet grid.");
  if (!sheet.cells || typeof sheet.cells !== "object" || Array.isArray(sheet.cells)) return fail("Invalid legacy cell map.");
  const entries = Object.entries(sheet.cells);
  if (entries.length > maxCells) return fail("Legacy worksheet exceeds the migration cell limit.");
  const cells: WorkbookDocumentSheet["cells"][number][] = [], cached: WorkbookDocumentResultCell[] = [];
  for (const [key, cell] of entries) {
    const match = /^(0|[1-9]\d*),(0|[1-9]\d*)$/.exec(key);
    if (!match) return fail("Invalid legacy cell coordinate.");
    const row = Number(match[1]), col = Number(match[2]);
    if (!Number.isSafeInteger(row) || !Number.isSafeInteger(col) || row >= rows || col >= cols) return fail("Legacy cell lies outside the worksheet grid.");
    const mapped = mapLegacyNativeCell(cell);
    cells.push({row, col, data: mapped.authored}); cached.push({row, col, data: mapped.cached});
  }
  const byCoordinate = (a: {row: number; col: number}, b: {row: number; col: number}) => a.row - b.row || a.col - b.col;
  cells.sort(byCoordinate); cached.sort(byCoordinate);
  const {cells: _cells, filteredRows = {}, filters, gridRows: _rows, gridCols: _cols, ...metadata} = sheet;
  if (filters !== undefined && (!filters || typeof filters !== "object" || Array.isArray(filters))) return fail("Invalid legacy worksheet filter.");
  if (filters !== undefined && Object.keys(filters).some(key => !["range", "criteria", "sort"].includes(key))) return fail("Unknown legacy filter field.");
  const authored = {...metadata, gridRows: rows, gridCols: cols, cells,
    borderEdges: mapLegacyNativeBorders(sheet.borderEdges, {rows, cols}),
    ...(sheet.dataValidationRules === undefined ? {} : {dataValidationRules: mapLegacyNativeValidation(sheet.dataValidationRules)}),
    ...(filters === undefined ? {} : {filters: {default: {...filters, hasHeaders: true, hasTotals: false}}})};
  return ownData({sheet: authored as unknown as WorkbookDocumentSheet, cached, filteredRows});
}
