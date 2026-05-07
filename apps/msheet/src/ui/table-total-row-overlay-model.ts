import {
  getCellLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "./spreadsheet-ui-layout";
import {
  normalizeBounds,
  type CellCoord,
  type SpreadsheetTable,
  type SpreadsheetTableTotalFunction,
} from "./spreadsheet-ui-session";

export interface TableTotalFunctionPickerModel {
  table: SpreadsheetTable;
  columnIndex: number;
  rect: LayoutRect;
  totalFunction: SpreadsheetTableTotalFunction;
}

export function getTableTotalFunctionPickerModel(
  tables: readonly SpreadsheetTable[],
  activeSheetId: string,
  activeCell: CellCoord,
  layout: GridLayoutMetrics,
): TableTotalFunctionPickerModel | null {
  for (const table of tables) {
    if (table.sheetId !== activeSheetId || !table.showTotals) continue;

    const bounds = normalizeBounds(table.range);
    if (
      activeCell.row !== bounds.bottomRight.row
      || activeCell.col < bounds.topLeft.col
      || activeCell.col > bounds.bottomRight.col
    ) {
      continue;
    }

    const columnIndex = activeCell.col - bounds.topLeft.col;
    const column = table.columns[columnIndex];
    if (!column) continue;

    const rect = getCellLayoutRect(layout, activeCell);
    if (!rect || rect.width <= 0 || rect.height <= 0) continue;

    return {
      table,
      columnIndex,
      rect,
      totalFunction: column.total?.function ?? "none",
    };
  }

  return null;
}
