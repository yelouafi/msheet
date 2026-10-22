import {ownData} from "@msheet/core/owned-data";
import {formatCellRange} from "./conditional-format-ranges";
import {getWorkbookTableStyleOptions} from "./workbook-toolbar-table";
import type {WorkbookSessionSnapshot} from "./workbook-session";

/**
 * The table design panel's model for the table it was opened on (its durable id), independent of the selection:
 * null once the table is gone (converted to a range, deleted, or removed by undo). Edits are disabled on a protected
 * sheet. Commands are plain descriptors; a rename is `{kind: "table.rename", tableId, name}`.
 */
export function getWorkbookTablePanelReadModel(snapshot: WorkbookSessionSnapshot, tableId: string) {
  const tables = snapshot.workbook.tables;
  const table = Object.hasOwn(tables, tableId) ? tables[tableId] : undefined;
  const sheet = table && snapshot.workbook.sheets.find(candidate => candidate.id === table.sheetId);
  if (!table || !sheet) return null;
  const enabled = !snapshot.workbook.sheet(table.sheetId).protection;
  return ownData({
    tableId, name: table.name, sheetId: table.sheetId, sheetName: sheet.name, rangeText: formatCellRange(table.range), enabled,
    styleOptions: getWorkbookTableStyleOptions(table, enabled),
    columns: table.columns.map(column => ({id: column.id, name: column.name})),
    convertToRangeCommand: enabled ? {kind: "table.convertToRange" as const, tableId, hiddenHeaderPolicy: "reveal" as const} : null,
  });
}
