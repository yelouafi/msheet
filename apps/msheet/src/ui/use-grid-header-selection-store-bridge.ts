import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useGridHeaderSelectionStoreBridge() {
  return useMemo(
    () => ({
      selectAllHeaders,
      selectColumnHeader: selectColumnHeaderInStore,
      selectRowHeader: selectRowHeaderInStore,
    }),
    [],
  );
}

function selectAllHeaders(rows: number, cols: number): boolean {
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
}

export function selectColumnHeaderInStore(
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

export function selectRowHeaderInStore(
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
