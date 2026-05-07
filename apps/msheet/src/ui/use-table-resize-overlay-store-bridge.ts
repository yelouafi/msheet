import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type {
  CellCoord,
  SpreadsheetTable,
} from "./spreadsheet-ui-session";

export interface TableResizeOverlayStoreBridge {
  activeCell: CellCoord;
  activeSheetId: string;
  editingCell: CellCoord | null;
  tables: SpreadsheetTable[];
}

export function useTableResizeOverlayStoreBridge(): TableResizeOverlayStoreBridge {
  const activeCell = useSpreadsheetStore((state) => state.selection.activeCell);
  const activeSheetId = useSpreadsheetStore((state) => state.activeSheetId);
  const editingCell = useSpreadsheetStore((state) => state.editingCell);
  const allTables = useSpreadsheetStore((state) => state.tables);

  return {
    activeCell,
    activeSheetId,
    editingCell,
    tables: Object.values(allTables).filter((table) => table.sheetId === activeSheetId),
  };
}
