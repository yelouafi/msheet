import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type {
  CellCoord,
  SpreadsheetTable,
} from "./spreadsheet-ui-session";

type SpreadsheetStoreState = ReturnType<typeof useSpreadsheetStore.getState>;

export interface TableTotalRowOverlayStoreBridge {
  activeCell: CellCoord;
  activeSheetId: string;
  editingCell: CellCoord | null;
  tables: SpreadsheetTable[];
  setTableColumnTotal: SpreadsheetStoreState["setTableColumnTotal"];
}

export function useTableTotalRowOverlayStoreBridge(): TableTotalRowOverlayStoreBridge {
  const activeCell = useSpreadsheetStore((state) => state.selection.activeCell);
  const activeSheetId = useSpreadsheetStore((state) => state.activeSheetId);
  const editingCell = useSpreadsheetStore((state) => state.editingCell);
  const allTables = useSpreadsheetStore((state) => state.tables);
  const setTableColumnTotal = useSpreadsheetStore((state) => state.setTableColumnTotal);

  return {
    activeCell,
    activeSheetId,
    editingCell,
    tables: Object.values(allTables).filter((table) => table.sheetId === activeSheetId),
    setTableColumnTotal,
  };
}
