import { useCallback } from "react";
import {
  clearSelectedAll,
  clearSelectedCells,
  clearSelectedFormatting,
} from "../store/toolbar-clear-model";
import { useGridFocusReturn } from "./use-grid-focus-return";

export interface ToolbarClearStoreBridge {
  clearSelectedAll: () => void;
  clearSelectedCells: () => void;
  clearSelectedFormatting: () => void;
}

export function useToolbarClearStoreBridge(): ToolbarClearStoreBridge {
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
