import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { isWholeColumnSelected, isWholeRowSelected } from "./grid-header-selection";

export function useGridHeaderStoreBridge() {
  return useMemo(
    () => ({
      extendColumnHeaderSelection: (col: number, rows: number) => {
        const state = useSpreadsheetStore.getState();
        state.extendSelection({ row: rows - 1, col });
        state.focusGrid();
      },
      extendRowHeaderSelection: (row: number, cols: number) => {
        const state = useSpreadsheetStore.getState();
        state.extendSelection({ row, col: cols - 1 });
        state.focusGrid();
      },
      prepareColumnHeaderContextMenu: (col: number, rows: number): boolean => {
        const state = useSpreadsheetStore.getState();
        if (state.editingCell || state.isFormulaMode()) {
          return false;
        }

        if (!isWholeColumnSelected(state.selection, col, rows)) {
          return selectColumnHeader(col, rows, false, false);
        }

        state.focusGrid();
        return true;
      },
      prepareRowHeaderContextMenu: (row: number, cols: number): boolean => {
        const state = useSpreadsheetStore.getState();
        if (state.editingCell || state.isFormulaMode()) {
          return false;
        }

        if (!isWholeRowSelected(state.selection, row, cols)) {
          return selectRowHeader(row, cols, false, false);
        }

        state.focusGrid();
        return true;
      },
      selectAllHeaders: (rows: number, cols: number): boolean => {
        const state = useSpreadsheetStore.getState();
        if (state.isFormulaMode()) return false;

        if (state.editingCell) {
          state.commitEdit();
        }

        const nextState = useSpreadsheetStore.getState();
        nextState.setSelection(
          { row: 0, col: 0 },
          { row: rows - 1, col: cols - 1 },
        );
        nextState.focusGrid();
        return true;
      },
      selectColumnHeader,
      selectRowHeader,
    }),
    [],
  );
}

function selectColumnHeader(
  col: number,
  rows: number,
  shift: boolean,
  additive: boolean,
): boolean {
  const state = useSpreadsheetStore.getState();
  if (state.isFormulaMode()) return false;

  if (state.editingCell) {
    state.commitEdit();
  }

  const nextState = useSpreadsheetStore.getState();
  if (shift) {
    const anchorCol = nextState.selection.activeCell.col;
    nextState.setSelection(
      { row: 0, col: anchorCol },
      { row: rows - 1, col },
    );
  } else if (additive) {
    nextState.addSelectionRange(
      { row: 0, col },
      { row: rows - 1, col },
    );
  } else {
    nextState.setSelection(
      { row: 0, col },
      { row: rows - 1, col },
    );
  }

  nextState.focusGrid();
  return true;
}

function selectRowHeader(
  row: number,
  cols: number,
  shift: boolean,
  additive: boolean,
): boolean {
  const state = useSpreadsheetStore.getState();
  if (state.isFormulaMode()) return false;

  if (state.editingCell) {
    state.commitEdit();
  }

  const nextState = useSpreadsheetStore.getState();
  if (shift) {
    const anchorRow = nextState.selection.activeCell.row;
    nextState.setSelection(
      { row: anchorRow, col: 0 },
      { row, col: cols - 1 },
    );
  } else if (additive) {
    nextState.addSelectionRange(
      { row, col: 0 },
      { row, col: cols - 1 },
    );
  } else {
    nextState.setSelection(
      { row, col: 0 },
      { row, col: cols - 1 },
    );
  }

  nextState.focusGrid();
  return true;
}
