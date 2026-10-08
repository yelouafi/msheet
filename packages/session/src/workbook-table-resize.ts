import {ownData, type Immutable} from "@msheet/core/owned-data";
import {normalizeBounds} from "@msheet/core/bounds";
import {getSpreadsheetTableVisibleBounds, getSpreadsheetTableTotalRowIndex} from "@msheet/core/tables";
import type {WorkbookCommand, WorkbookSnapshot, CommandRejection} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";

export type WorkbookTableResizeCommand = {readonly kind: "session.resizeTable"; readonly tableId: string;
  readonly expectedRevision: number; readonly end: {readonly row: number; readonly col: number}};

export function getWorkbookTableResizeReadModel(snapshot: WorkbookSessionSnapshot) {
  if (snapshot.editing || snapshot.workbook.sheet(snapshot.activeSheetId).protection) return null;
  const cell = snapshot.selection.activeCell;
  const table = Object.values(snapshot.workbook.tables).find(table => {
    const bounds = getSpreadsheetTableVisibleBounds(table);
    return table.sheetId === snapshot.activeSheetId && bounds && cell.row >= bounds.topLeft.row && cell.row <= bounds.bottomRight.row
      && cell.col >= bounds.topLeft.col && cell.col <= bounds.bottomRight.col;
  });
  if (!table) return null;
  const bounds = normalizeBounds(table.range), sheet = snapshot.workbook.sheet(table.sheetId);
  return ownData({tableId: table.id, sheetId: table.sheetId, bounds,
    minimumEnd: {row: bounds.topLeft.row + Math.max(1, (table.hasHeaders ? 1 : 0) + (table.showTotals ? 1 : 0)) - 1, col: bounds.topLeft.col},
    maximumEnd: {row: sheet.rows - 1, col: sheet.columns - 1},
    command: {kind: "session.resizeTable" as const, tableId: table.id, expectedRevision: snapshot.workbook.revision, end: bounds.bottomRight}});
}

export function prepareWorkbookTableResizeCommand(workbook: WorkbookSnapshot, intent: Immutable<WorkbookTableResizeCommand>):
  {readonly status: "prepared"; readonly command: WorkbookCommand} | CommandRejection {
  if (intent.expectedRevision !== workbook.revision)
    return {status: "rejected", code: "staleRevision", message: "The workbook changed during table resizing."};
  const table = Object.hasOwn(workbook.tables, intent.tableId) ? workbook.tables[intent.tableId] : undefined;
  if (!table) return {status: "rejected", code: "missingTable", message: "The table no longer exists."};
  const bounds = normalizeBounds(table.range), sheet = workbook.sheet(table.sheetId);
  const bodyRows = intent.end?.row - bounds.topLeft.row + 1 - (table.hasHeaders ? 1 : 0) - (getSpreadsheetTableTotalRowIndex(table) === null ? 0 : 1);
  const columns = intent.end?.col - bounds.topLeft.col + 1;
  if (!Number.isSafeInteger(bodyRows) || bodyRows < 0 || intent.end.row < bounds.topLeft.row || !Number.isSafeInteger(columns) || columns < 1
    || intent.end.row >= sheet.rows || intent.end.col >= sheet.columns)
    return {status: "rejected", code: "invalidTableSize", message: "The table must retain its header and totals rows and a nonempty range inside the worksheet."};
  const rows: WorkbookCommand = {kind: "table.resizeRows", tableId: table.id, bodyRows, newRowsPolicy: "preserve", totalsContentPolicy: "reject"};
  const cols: WorkbookCommand = {kind: "table.resizeColumns", tableId: table.id, columns, totalsContentPolicy: "reject"};
  // Contract the footprint before expanding its other axis. The runtime batch
  // publishes once and rolls back the whole resize if either stage is rejected.
  const commands = intent.end.row < bounds.bottomRight.row ? [rows, cols] : [cols, rows];
  return {status: "prepared", command: {kind: "workbook.batch", commands}};
}
