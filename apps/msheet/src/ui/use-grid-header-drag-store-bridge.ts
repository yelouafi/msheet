import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useGridHeaderDragStoreBridge() {
  return useMemo(
    () => ({
      extendColumnHeaderSelection,
      extendRowHeaderSelection,
    }),
    [],
  );
}

function extendColumnHeaderSelection(col: number, rows: number) {
  const state = useSpreadsheetStore.getState();
  state.extendSelection({ row: rows - 1, col });
  state.focusGrid();
}

function extendRowHeaderSelection(row: number, cols: number) {
  const state = useSpreadsheetStore.getState();
  state.extendSelection({ row, col: cols - 1 });
  state.focusGrid();
}
