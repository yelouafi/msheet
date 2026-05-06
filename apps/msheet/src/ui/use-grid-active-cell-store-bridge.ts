import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { CellCoord } from "./spreadsheet-ui-session";

export interface GridActiveCellStoreBridge {
  activeCell: CellCoord;
  activeSheetId: string;
}

export function useGridActiveCellStoreBridge(): GridActiveCellStoreBridge {
  const activeSheetId = useSpreadsheetStore((state) => state.activeSheetId);
  const activeCell = useSpreadsheetStore((state) => state.selection.activeCell);

  return {
    activeCell,
    activeSheetId,
  };
}
