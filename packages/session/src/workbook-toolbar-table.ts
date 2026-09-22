import { ownData } from "@msheet/core/owned-data";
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
  const tableId = activeTable.id, style = normalizeSpreadsheetTableStyleOptions(undefined, activeTable.style);
  const enabled = !snapshot.workbook.sheet(activeTable.sheetId).protection;
  const option = (id: string, key: keyof typeof style, available = true) => ({id, checked: style[key], enabled: enabled && available,
    command: {kind: "table.setStyle" as const, tableId, options: {[key]: !style[key]}}});
  const options = [
    option("headerRow", "showHeaderRow", activeTable.hasHeaders),
    {id: "totalRow", checked: !!activeTable.showTotals, enabled,
      command: {kind: "table.setTotalsVisible" as const, tableId, visible: !activeTable.showTotals}},
    option("bandedRows", "bandedRows"), option("bandedColumns", "bandedColumns"),
    option("firstColumn", "firstColumn"), option("lastColumn", "lastColumn"),
    option("filterButton", "showFilterButtons", activeTable.hasHeaders && style.showHeaderRow),
  ];
  const column = snapshot.selection.activeCell.col - normalizeBounds(activeTable.range).topLeft.col;
  const columnEdits = ([{id: "insertBefore", operation: "insert", index: column},
    {id: "insertAfter", operation: "insert", index: column + 1}, {id: "delete", operation: "delete", index: column}] as const)
    .map(option => ({id: option.id, enabled: enabled && (option.operation !== "delete" || activeTable.columns.length > 1),
      command: {kind: "session.spliceTableColumns" as const, tableId, operation: option.operation, index: option.index, count: 1, expectedRevision: snapshot.workbook.revision}}));
  const bounds = normalizeBounds(activeTable.range), bodyStart = bounds.topLeft.row + (activeTable.hasHeaders ? 1 : 0);
  const bodyRows = Math.max(0, bounds.bottomRight.row - bodyStart + 1 - (activeTable.showTotals ? 1 : 0));
  const bodyIndex = snapshot.selection.activeCell.row - bodyStart;
  const rowEdits = ([{id: "insertBefore", operation: "insert", index: Math.max(0, Math.min(bodyRows, bodyIndex))},
    {id: "insertAfter", operation: "insert", index: Math.max(0, Math.min(bodyRows, bodyIndex + 1))},
    {id: "delete", operation: "delete", index: bodyIndex}] as const)
    .map(option => ({id: option.id, enabled: enabled && (option.operation !== "delete"
      || bodyIndex >= 0 && bodyIndex < bodyRows && (bodyRows > 1 || activeTable.hasHeaders || !!activeTable.showTotals)),
      command: {kind: "session.spliceTableRows" as const, tableId, operation: option.operation, index: option.index, count: 1, expectedRevision: snapshot.workbook.revision}}));
  return ownData({activeTable, enabled, columnEdits, rowEdits, convertToRangeCommand: {kind: "table.delete" as const, tableIds: [tableId]}, styleOptions: {options}});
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
