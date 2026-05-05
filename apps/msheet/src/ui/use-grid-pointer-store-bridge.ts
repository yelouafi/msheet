import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { CellCoord } from "./spreadsheet-ui-session";

export function useGridPointerStoreBridge() {
  return useMemo(
    () => ({
      pointerDownOnCell: (
        coord: CellCoord,
        shift: boolean,
        additive: boolean,
      ): boolean => {
        useSpreadsheetStore.getState().pointerDownOnCell(coord, shift, additive);
        return useSpreadsheetStore.getState().pointerMode === "formulaRef";
      },
      pointerMoveToCell: (coord: CellCoord) => {
        useSpreadsheetStore.getState().pointerMoveToCell(coord);
      },
      pointerUp: () => {
        useSpreadsheetStore.getState().pointerUp();
      },
    }),
    [],
  );
}
