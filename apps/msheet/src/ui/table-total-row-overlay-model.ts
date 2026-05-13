import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
import {
  createGridTableTotalRowOverlayViewModel,
  type GridTableTotalRowOverlayViewModel,
} from "./spreadsheet-ui-renderer";
import {
  type CellCoord,
  type SpreadsheetTable,
  type SpreadsheetTableTotalFunction,
} from "./spreadsheet-ui-session";

export type TableTotalFunctionPickerModel = GridTableTotalRowOverlayViewModel<
  SpreadsheetTable,
  SpreadsheetTableTotalFunction
>;

export function getTableTotalFunctionPickerModel(
  tables: readonly SpreadsheetTable[],
  activeSheetId: string,
  activeCell: CellCoord,
  editingCell: CellCoord | null,
  layout: GridLayoutMetrics,
  renderTransaction: GridRenderTransaction,
): TableTotalFunctionPickerModel | null {
  return createGridTableTotalRowOverlayViewModel<
    SpreadsheetTable,
    SpreadsheetTableTotalFunction
  >({
    activeCell,
    activeSheetId,
    defaultTotalFunction: "none",
    editingCell,
    layout,
    renderTransaction,
    tables,
  });
}
