import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  createGridInteractionController,
} from "./spreadsheet-ui-renderer";
import {
  selectColumnHeaderInStore,
  selectRowHeaderInStore,
} from "./use-grid-header-selection-store-bridge";

const gridInteractionController = createGridInteractionController();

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

  if (!gridInteractionController.isSelectionWholeColumn(state.selection, col, rows)) {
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

  if (!gridInteractionController.isSelectionWholeRow(state.selection, row, cols)) {
    return selectRowHeaderInStore(row, cols, false, false);
  }

  state.focusGrid();
  return true;
}
