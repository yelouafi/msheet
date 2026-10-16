import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import { createPivotRegionSource } from "@msheet/pivot";
import { ownData } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord as record } from "../model/document-record";
import { decodeDocumentPivotSources } from "./document-pivot-sources";
import { decodeDocumentPivotFields } from "./document-pivot-fields";
import { decodeDocumentPivotRecords } from "./document-pivot-records";

/** Historical capture validation deliberately has no live worksheet/table reads.
 * A retained table source may describe an older schema or a retired table owner.
 * Current source revision and result-owner compatibility are checked separately. */
export function decodeDocumentPivotSnapshot(input: unknown, budget: CalculationBudget) {
  const value = record(input, ["source", "sheetId", "fields", "records", "sourceRows", "headerRow", "dataRange"]);
  if (typeof value.sheetId !== "string" || !value.sheetId.length) throw new TypeError("Invalid retained Pivot worksheet.");
  const sourceInput = record(value.source, ["id", "kind", "revision", "refreshPolicy", "tableId", "sheetId", "range", "fieldIds", "fields", "headerRow", "dataRange"]);
  if (typeof sourceInput.id !== "string") throw new TypeError("Invalid retained Pivot source identity.");
  // The catalog here describes historical identities only, not current owners.
  const grid = {rows: MAX_ROWS, cols: MAX_COLS};
  const sources = decodeDocumentPivotSources({[sourceInput.id]: sourceInput},
    {[value.sheetId]: {gridRows: grid.rows, gridCols: grid.cols}},
    typeof sourceInput.tableId === "string" ? {[sourceInput.tableId]: {id: sourceInput.tableId}} : {}, budget);
  const source = sources[sourceInput.id];
  const fields = decodeDocumentPivotFields(value.fields, grid.cols, budget);
  const coord = (input: unknown) => {
    const value = record(input, ["row", "col"]);
    if (typeof value.row !== "number" || !Number.isSafeInteger(value.row) || value.row < 0 || value.row >= grid.rows
      || typeof value.col !== "number" || !Number.isSafeInteger(value.col) || value.col < 0 || value.col >= grid.cols) throw new TypeError("Invalid retained Pivot coordinate.");
    return {row: value.row, col: value.col};
  };
  let dataRange = null;
  if (value.dataRange !== null) {
    const input = record(value.dataRange, ["start", "end"]);
    dataRange = {start: coord(input.start), end: coord(input.end)};
  }
  if (value.headerRow !== null && typeof value.headerRow !== "number") throw new TypeError("Invalid retained Pivot header row.");
  const geometry = {sheetId: value.sheetId, fields: fields.map(field => ({id: field.id, name: field.name, sourceColumn: field.sourceColumn})), headerRow: value.headerRow, dataRange};
  createPivotRegionSource({...geometry, id: source.id}, grid);
  if (source.kind === "region") {
    if (!equalData(source.fields, geometry.fields) || source.headerRow !== geometry.headerRow || !equalData(source.dataRange, dataRange)) throw new TypeError("Retained Pivot region geometry disagrees with its source.");
  } else if (source.kind === "range") {
    const expectedRange = source.range.start.row === source.range.end.row ? null
      : {start: {row: source.range.start.row + 1, col: source.range.start.col}, end: source.range.end};
    if (geometry.headerRow !== source.range.start.row || !equalData(dataRange, expectedRange) || source.fieldIds.length !== fields.length
      || fields.some((field, index) => field.id !== source.fieldIds[index] || field.sourceColumn !== source.range.start.col + index)) throw new TypeError("Retained Pivot range schema disagrees with its source.");
  } else {
    // Table captures own a contiguous ordered column schema even if their former
    // table no longer exists. Explicit regions may use noncontiguous columns.
    const first = fields[0].sourceColumn;
    if (fields.some((field, index) => field.sourceColumn !== first + index)
      || dataRange && (dataRange.start.col !== first || dataRange.end.col !== first + fields.length - 1)
      || dataRange && geometry.headerRow !== null && geometry.headerRow !== dataRange.start.row - 1) throw new TypeError("Invalid retained Pivot table geometry.");
  }
  const captured = decodeDocumentPivotRecords(value.records, value.sourceRows, fields.map(field => field.id), dataRange, budget);
  for (const row of captured.records) for (const field of fields) {
    budget.charge("maxCellReads", 1);
    const item = row[field.id];
    if (item === null || field.kind === "mixed") continue;
    const valid = field.kind === "text" ? typeof item === "string" : field.kind === "boolean" ? typeof item === "boolean"
      : field.kind === "blank" ? false : typeof item === "object" && item.kind === "number";
    if (!valid) throw new TypeError("Retained Pivot record contradicts its field type.");
  }
  return ownData({source, ...geometry, fields, ...captured});
}
