import { ownData } from "@msheet/core/owned-data";
import { normalizeBounds } from "@msheet/core/bounds";
import { getSpreadsheetTableTotalRowIndex } from "@msheet/core/tables";
import type { WorkbookSessionSnapshot } from "./workbook-session";

/** Active totals cell and stable-column command descriptors, without UI geometry. */
export function getWorkbookTableTotalReadModel(snapshot: WorkbookSessionSnapshot) {
  if (snapshot.editing) return null;
  const cell = snapshot.selection.activeCell;
  const table = Object.values(snapshot.workbook.tables).find(table => {
    const bounds = normalizeBounds(table.range);
    return table.sheetId === snapshot.activeSheetId && getSpreadsheetTableTotalRowIndex(table) === cell.row
      && cell.col >= bounds.topLeft.col && cell.col <= bounds.bottomRight.col;
  });
  if (!table) return null;
  const index = cell.col - normalizeBounds(table.range).topLeft.col, column = table.columns[index];
  if (!column) return null;
  const functions = ["none", "sum", "average", "count", "countNums", "min", "max", "stdDev", "var"] as const;
  return ownData({id: JSON.stringify([table.id, column.id]), sheetId: table.sheetId, cell, tableId: table.id, columnId: column.id,
    enabled: !snapshot.workbook.sheet(table.sheetId).protection,
    selected: column.total?.customFormula ? "custom" as const : column.total?.function ?? "none",
    customFormula: column.total?.customFormula ?? null,
    options: functions.map(id => ({id, command: {kind: "table.setColumnTotal" as const, tableId: table.id, columnId: column.id,
      total: id === "none" ? {kind: "none" as const} : {kind: "aggregate" as const, function: id}}}))});
}
