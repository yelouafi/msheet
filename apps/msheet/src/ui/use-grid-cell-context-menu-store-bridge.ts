import { useMemo } from "react";
import { isGridCellSelected } from "../store/grid-read-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  isWholeColumnSelected,
  isWholeRowSelected,
} from "./grid-header-selection";
import type { GridContextMenuKind } from "./grid-context-menu-types";
import type { CellCoord, SelectionState } from "./spreadsheet-ui-session";

function getCellContextMenuKind(
  selection: SelectionState,
  coord: CellCoord,
  rows: number,
  cols: number,
): GridContextMenuKind {
  const wholeRowSelected = isWholeRowSelected(selection, coord.row, cols);
  const wholeColumnSelected = isWholeColumnSelected(selection, coord.col, rows);

  if (wholeRowSelected && !wholeColumnSelected) {
    return "row";
  }

  if (wholeColumnSelected && !wholeRowSelected) {
    return "column";
  }

  return "cell";
}

export function useGridCellContextMenuStoreBridge() {
  return useMemo(
    () => ({
      prepareCellContextMenu: (
        coord: CellCoord,
        rows: number,
        cols: number,
      ): GridContextMenuKind | null => {
        const state = useSpreadsheetStore.getState();
        if (state.editingCell || state.isFormulaMode()) {
          return null;
        }

        const kind = getCellContextMenuKind(state.selection, coord, rows, cols);
        if (!isGridCellSelected(coord.row, coord.col)) {
          state.setActiveCell(coord);
        }

        state.focusGrid();
        return kind;
      },
    }),
    [],
  );
}
