import { ownData, type Immutable } from "@msheet/core/owned-data";
import type { SpreadsheetTable } from "@msheet/core/types";
import { isCoordInBounds, normalizeBounds } from "@msheet/core/bounds";
import { getSpreadsheetTableVisibleBounds, normalizeSpreadsheetTableStyleOptions } from "@msheet/core/tables";
import type { WorkbookSessionSnapshot } from "./workbook-session";

/** Active table follows the visible table body/header, independently of the
 * shape of the selected range. Commands capture the table's durable identity. */
export function getWorkbookToolbarTableReadModel(snapshot: WorkbookSessionSnapshot) {
  const activeTable = snapshot.editing ? null : Object.values(snapshot.workbook.tables).find(table => {
    if (table.sheetId !== snapshot.activeSheetId) return false;
    const bounds = getSpreadsheetTableVisibleBounds(table);
    return !!bounds && isCoordInBounds(bounds, snapshot.selection.activeCell);
  }) ?? null;
  if (!activeTable) return ownData({activeTable: null, enabled: false, convertToRangeCommand: null, styleOptions: null, columnEdits: [], rowEdits: []});
  const tableId = activeTable.id;
  const enabled = !snapshot.workbook.sheet(activeTable.sheetId).protection;
  const options = getWorkbookTableStyleOptions(activeTable, enabled);
  const bounds = normalizeBounds(activeTable.range);
  const singleRange = snapshot.selection.ranges.length === 1;
  const selection = normalizeBounds(snapshot.selection.ranges[0] ?? {
    start: snapshot.selection.activeCell, end: snapshot.selection.activeCell,
  });
  const firstColumn = Math.max(bounds.topLeft.col, selection.topLeft.col);
  const lastColumn = Math.min(bounds.bottomRight.col, selection.bottomRight.col);
  const column = firstColumn - bounds.topLeft.col;
  const columnCount = Math.max(0, lastColumn - firstColumn + 1);
  const columnEdits = ([{id: "insertBefore", operation: "insert", index: column},
    {id: "insertAfter", operation: "insert", index: column + columnCount}, {id: "delete", operation: "delete", index: column}] as const)
    .map(option => ({id: option.id, enabled: enabled && singleRange && columnCount > 0
      && (option.operation !== "delete" || columnCount < activeTable.columns.length),
      command: {kind: "session.spliceTableColumns" as const, tableId, operation: option.operation, index: option.index, count: columnCount, expectedRevision: snapshot.workbook.revision}}));
  const bodyStart = bounds.topLeft.row + (activeTable.hasHeaders ? 1 : 0);
  const bodyRows = Math.max(0, bounds.bottomRight.row - bodyStart + 1 - (activeTable.showTotals ? 1 : 0));
  const activeBodyIndex = snapshot.selection.activeCell.row - bodyStart;
  const activeInBody = activeBodyIndex >= 0 && activeBodyIndex < bodyRows;
  const firstRow = Math.max(bodyStart, selection.topLeft.row);
  const lastRow = Math.min(bodyStart + bodyRows - 1, selection.bottomRight.row);
  // Header/totals cells retain their nearest insertion boundary. Body edits
  // cover the selected rows, clipped to exclude headers and totals.
  const bodyIndex = activeInBody ? firstRow - bodyStart : activeBodyIndex;
  const rowCount = activeInBody ? Math.max(0, lastRow - firstRow + 1) : 1;
  const rowEdits = ([{id: "insertBefore", operation: "insert", index: Math.max(0, Math.min(bodyRows, bodyIndex))},
    {id: "insertAfter", operation: "insert", index: Math.max(0, Math.min(bodyRows, bodyIndex + rowCount))},
    {id: "delete", operation: "delete", index: bodyIndex}] as const)
    .map(option => ({id: option.id, enabled: enabled && singleRange && rowCount > 0 && (option.operation !== "delete"
      || activeInBody && (bodyRows > rowCount || activeTable.hasHeaders || !!activeTable.showTotals)),
      command: {kind: "session.spliceTableRows" as const, tableId, operation: option.operation, index: option.index, count: rowCount, expectedRevision: snapshot.workbook.revision}}));
  return ownData({activeTable, enabled, columnEdits, rowEdits, convertToRangeCommand: {kind: "table.convertToRange" as const, tableId, hiddenHeaderPolicy: "reveal" as const}, styleOptions: {options}});
}

/**
 * The style toggles of one table (header row, total row, banding, first/last column, filter buttons): each option
 * carries the command that flips it. `enabled` is false on a protected sheet.
 */
export function getWorkbookTableStyleOptions(table: Immutable<SpreadsheetTable>, enabled: boolean) {
  const tableId = table.id, style = normalizeSpreadsheetTableStyleOptions(undefined, table.style);
  const option = (id: string, key: keyof typeof style, available = true) => ({id, checked: style[key], enabled: enabled && available,
    command: {kind: "table.setStyle" as const, tableId, options: {[key]: !style[key]}}});
  return [
    option("headerRow", "showHeaderRow", table.hasHeaders),
    {id: "totalRow", checked: !!table.showTotals, enabled,
      command: {kind: "table.setTotalsVisible" as const, tableId, visible: !table.showTotals}},
    option("bandedRows", "bandedRows"), option("bandedColumns", "bandedColumns"),
    option("firstColumn", "firstColumn"), option("lastColumn", "lastColumn"),
    option("filterButton", "showFilterButtons", table.hasHeaders && style.showHeaderRow),
  ];
}

export interface WorkbookTableColumnCommand {
  readonly kind: "session.spliceTableColumns";
  readonly tableId: string;
  readonly operation: "insert" | "delete";
  readonly index: number;
  readonly count: number;
  readonly expectedRevision: number;
}

export interface WorkbookTableRowCommand {
  readonly kind: "session.spliceTableRows";
  readonly tableId: string;
  readonly operation: "insert" | "delete";
  /** Zero-based index within the data body, excluding headers and totals. */
  readonly index: number;
  readonly count: number;
  readonly expectedRevision: number;
}

/** Select the edited table band, using post-edit visible bounds. */
export function completeWorkbookTableStructureEdit(workbook: WorkbookSessionSnapshot["workbook"], command: WorkbookTableColumnCommand | WorkbookTableRowCommand) {
  const table = workbook.tables[command.tableId];
  const bounds = table && getSpreadsheetTableVisibleBounds(table);
  if (!table || !bounds) return null;
  const start = {...bounds.topLeft}, end = {...bounds.bottomRight};
  if (command.kind === "session.spliceTableColumns") {
    start.col = Math.min(end.col, start.col + command.index);
    end.col = Math.min(end.col, start.col + (command.operation === "insert" ? command.count - 1 : 0));
  } else {
    const bodyStart = normalizeBounds(table.range).topLeft.row + (table.hasHeaders ? 1 : 0);
    start.row = Math.max(start.row, Math.min(end.row - (table.showTotals ? 1 : 0), bodyStart + command.index));
    end.row = Math.max(start.row, Math.min(end.row - (table.showTotals ? 1 : 0), start.row + (command.operation === "insert" ? command.count - 1 : 0)));
  }
  return {activeSheetId: table.sheetId, selection: {activeCell: start, ranges: [{start, end}]}};
}
