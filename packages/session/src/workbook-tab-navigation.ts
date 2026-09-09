import { isCoordInBounds, isSingleCellBounds, normalizeBounds } from "@msheet/core/bounds";
import { createSelection } from "@msheet/core/selection";
import { getSpreadsheetTableDataBodyBounds } from "@msheet/core/tables";
import type { WorkbookCommand } from "@msheet/workbook-runtime";
import type { WorkbookSessionSnapshot } from "./workbook-session";
import { navigateWorkbookSelection } from "./workbook-navigation";

export function prepareWorkbookTabNavigation(snapshot: WorkbookSessionSnapshot, backwards: boolean) {
  const sheetId = snapshot.activeSheetId, sheet = snapshot.workbook.sheet(sheetId);
  const selection = snapshot.selection, cell = selection.activeCell;
  const fallback = () => ({sheetId, selection: navigateWorkbookSelection(sheet, selection, backwards ? "left" : "right", false).selection});
  if (selection.ranges.length !== 1 || !isSingleCellBounds(normalizeBounds(selection.ranges[0]))) return fallback();
  const table = Object.values(snapshot.workbook.tables).find(table => {
    const body = getSpreadsheetTableDataBodyBounds(table);
    return table.sheetId === sheetId && body && isCoordInBounds(body, cell);
  });
  if (!table) return fallback();
  const body = getSpreadsheetTableDataBodyBounds(table)!;
  const visible = (axis: "row" | "col", start: number, step: number, low: number, high: number): number | null => {
    const hidden = axis === "row" ? sheet.hiddenRows : sheet.hiddenColumns;
    const groups = axis === "row" ? sheet.rowGroups : sheet.columnGroups;
    for (let index = start; index >= low && index <= high; index += step) {
      const group = groups.find(group => group.collapsed && index >= group.start && index <= group.end);
      if (group) { index = step > 0 ? group.end : group.start; continue; }
      if (!hidden[index] && !(axis === "row" && sheet.filteredRows[index])) return index;
    }
    return null;
  };
  const step = backwards ? -1 : 1;
  const col = visible("col", cell.col + step, step, body.topLeft.col, body.bottomRight.col);
  if (col !== null) return {sheetId, selection: createSelection({row: cell.row, col})};
  const firstCol = visible("col", backwards ? body.bottomRight.col : body.topLeft.col, step, body.topLeft.col, body.bottomRight.col);
  if (firstCol === null) return fallback();
  const row = visible("row", cell.row + step, step, body.topLeft.row, body.bottomRight.row);
  if (row !== null) return {sheetId, selection: createSelection({row, col: firstCol})};
  if (backwards) return fallback();
  const index = body.bottomRight.row + 1;
  const command: WorkbookCommand = {kind: "table.spliceRows", tableId: table.id,
    operation: "insert", index: index - body.topLeft.row, count: 1};
  return {sheetId, selection: createSelection({row: index, col: firstCol}), command};
}
