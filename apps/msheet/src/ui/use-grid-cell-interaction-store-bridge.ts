import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { CellCoord } from "./spreadsheet-ui-session";

export function useGridCellInteractionStoreBridge() {
  return useMemo(
    () => ({
      doubleClickCell: (coord: CellCoord) => {
        useSpreadsheetStore.getState().doubleClickCell(coord);
      },
    }),
    [],
  );
}
