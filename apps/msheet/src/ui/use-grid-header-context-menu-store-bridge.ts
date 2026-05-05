import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { isWholeColumnSelected, isWholeRowSelected } from "./grid-header-selection";
import {
  selectColumnHeaderInStore,
  selectRowHeaderInStore,
} from "./use-grid-header-selection-store-bridge";

export function useGridHeaderContextMenuStoreBridge() {
  return useMemo(
    () => ({
      prepareColumnHeaderContextMenu,
      prepareRowHeaderContextMenu,
    }),
    [],
  );
}

function prepareColumnHeaderContextMenu(col: number, rows: number): boolean {
  const state = useSpreadsheetStore.getState();
  if (state.editingCell || state.isFormulaMode()) {
    return false;
  }

  if (!isWholeColumnSelected(state.selection, col, rows)) {
    return selectColumnHeaderInStore(col, rows, false, false);
  }

  state.focusGrid();
  return true;
}

function prepareRowHeaderContextMenu(row: number, cols: number): boolean {
  const state = useSpreadsheetStore.getState();
  if (state.editingCell || state.isFormulaMode()) {
    return false;
  }

  if (!isWholeRowSelected(state.selection, row, cols)) {
    return selectRowHeaderInStore(row, cols, false, false);
  }

  state.focusGrid();
  return true;
}
