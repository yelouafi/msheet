import { useCallback } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { useGridFocusReturn } from "./use-grid-focus-return";

type SpreadsheetStoreState = ReturnType<typeof useSpreadsheetStore.getState>;

export interface ToolbarClearStoreBridge {
  clearSelectedAll: SpreadsheetStoreState["clearSelectedAll"];
  clearSelectedCells: SpreadsheetStoreState["clearSelectedCells"];
  clearSelectedFormatting: SpreadsheetStoreState["clearSelectedFormatting"];
}

export function useToolbarClearStoreBridge(): ToolbarClearStoreBridge {
  const clearSelectedCells = useSpreadsheetStore((state) => state.clearSelectedCells);
  const clearSelectedFormatting = useSpreadsheetStore((state) => state.clearSelectedFormatting);
  const clearSelectedAll = useSpreadsheetStore((state) => state.clearSelectedAll);
  const returnFocusToGrid = useGridFocusReturn();
  const clearSelectedAllAndFocus = useCallback(() => {
    clearSelectedAll();
    returnFocusToGrid();
  }, [clearSelectedAll, returnFocusToGrid]);
  const clearSelectedCellsAndFocus = useCallback(() => {
    clearSelectedCells();
    returnFocusToGrid();
  }, [clearSelectedCells, returnFocusToGrid]);
  const clearSelectedFormattingAndFocus = useCallback(() => {
    clearSelectedFormatting();
    returnFocusToGrid();
  }, [clearSelectedFormatting, returnFocusToGrid]);

  return {
    clearSelectedAll: clearSelectedAllAndFocus,
    clearSelectedCells: clearSelectedCellsAndFocus,
    clearSelectedFormatting: clearSelectedFormattingAndFocus,
  };
}
