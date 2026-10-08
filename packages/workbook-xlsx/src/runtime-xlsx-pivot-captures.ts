import {isError} from "@msheet/core/errors";
import {cellKey} from "@msheet/core/cell-address";
import {resolvePivotSource} from "@msheet/pivot";
import type {WorkbookImportDocument} from "@msheet/workbook-runtime";
import type {XlsxWorkbook} from "@msheet/xlsx";
import type {XlsxBridgeDocument} from "./xlsx-bridge-document";
import {coreCellToCellData} from "./xlsx-codec-cells-styles";
import {WarningBag, MAX_XLSX_ROWS, MAX_XLSX_COLUMNS} from "./xlsx-codec-shared";

/** Cache records are source inputs, never trusted calculation outputs. Worksheet
 * cells remain untouched; runtime validates and calculates these retained inputs. */
export function mapRuntimeXlsxPivotCaptures(raw: XlsxWorkbook, mapped: XlsxBridgeDocument, warnings: WarningBag) {
  const captures: Record<string, NonNullable<WorkbookImportDocument["capturedPivotSources"]>[string]> = {};
  for (const cache of raw.pivotCaches ?? []) {
    if (cache.refreshOnLoad || cache.records === undefined) continue;
    const sourceId = `xlsx-pivot-source-${cache.cacheId}`, source = mapped.pivotSources?.[sourceId];
    if (!source) continue;
    const table = source.kind === "table" ? mapped.tables?.[source.tableId] : undefined;
    const sheetId = source.kind === "range" ? source.sheetId : table!.sheetId;
    const sheet = mapped.sheets[sheetId];
    const fieldIds = source.kind === "range" ? source.fieldIds : table!.columns.map(column => column.id);
    const range = source.kind === "range" ? source.range : table!.range;
    const headerRow = source.kind === "range" || table!.hasHeaders ? range.start.row : null;
    const firstRow = range.start.row + (headerRow === null ? 0 : 1);
    const cacheFields = cache.fields.filter(field => field.databaseField !== false);
    // A synthetic reader derives field types from retained values and format
    // metadata without editing the imported source sheet or consulting its values.
    const rows = cache.records.map(record => record.map((value, col) => {
      const format = sheet.cells[cellKey(firstRow, range.start.col + col)]?.format;
      return coreCellToCellData({row: firstRow, col: range.start.col + col, value}, warnings, sheet.name,
        {numberFormat: format?.displayFormat}, raw.dateSystem) ?? {input: "", value: null};
    }));
    const resolved = resolvePivotSource({id: sourceId, kind: "range", revision: 1, refreshPolicy: "manual",
      sheetId, fieldIds, range: {start: {row: 0, col: range.start.col}, end: {row: rows.length, col: range.end.col}}}, {
      grid: {rows: MAX_XLSX_ROWS + 1, cols: MAX_XLSX_COLUMNS}, hasSheet: id => id === sheetId, getTable: () => undefined,
      getCellData: (_id, row, col) => row === 0
        ? {input: cacheFields[col - range.start.col].name, value: cacheFields[col - range.start.col].name}
        : rows[row - 1]?.[col - range.start.col],
    });
    const capturedSource = source.kind === "range"
      ? {...source, range: {...range, end: {...range.end, row: range.start.row + rows.length}}}
      : source;
    if (source.kind === "range" && capturedSource.kind === "range" && capturedSource.range.end.row !== source.range.end.row) {
      mapped.pivotSources![sourceId] = {...source, revision: source.revision + 1};
    }
    const capture = {...resolved, source: capturedSource, headerRow,
      dataRange: rows.length ? {start: {row: firstRow, col: range.start.col}, end: {row: firstRow + rows.length - 1, col: range.end.col}} : null,
      sourceRows: rows.map((_, index) => firstRow + index),
      records: resolved.records.map(record => Object.fromEntries(Object.entries(record).map(([id, value]) =>
        [id, isError(value) ? {kind: "error" as const, type: value.type, ...(value.message === undefined ? {} : {message: value.message})} : value]))),
    };
    for (const pivot of Object.values(mapped.pivotTables ?? {})) if (pivot.sourceId === sourceId) captures[pivot.id] = capture;
  }
  return captures;
}
