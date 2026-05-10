import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { CellCoord } from "./spreadsheet-ui-session";

export function useGridCellContextMenuStoreBridge() {
  return useMemo(
    () => ({
      prepareCellContextMenu: (
        coord: CellCoord,
        isSelected: boolean,
      ): boolean => {
        const state = useSpreadsheetStore.getState();
        if (state.editingCell || state.isFormulaMode()) {
          return false;
        }

        if (!isSelected) {
          state.setActiveCell(coord);
        }

        state.focusGrid();
        return true;
      },
    }),
    [],
  );
}
