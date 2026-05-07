import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { findActiveTable } from "./table-resize-overlay-model";
import type { SpreadsheetTable } from "./spreadsheet-ui-session";

type SpreadsheetStoreState = ReturnType<typeof useSpreadsheetStore.getState>;

export interface ToolbarTableStoreBridge {
  activeTable: SpreadsheetTable | null;
  activeTableColumnIndex: number;
  removeTable: SpreadsheetStoreState["removeTable"];
  renameTable: SpreadsheetStoreState["renameTable"];
  setTableColumnTotal: SpreadsheetStoreState["setTableColumnTotal"];
  setTableTotalRow: SpreadsheetStoreState["setTableTotalRow"];
}

export function useToolbarTableStoreBridge(): ToolbarTableStoreBridge {
  const activeCell = useSpreadsheetStore((state) => state.selection.activeCell);
  const activeSheetId = useSpreadsheetStore((state) => state.activeSheetId);
  const editingCell = useSpreadsheetStore((state) => state.editingCell);
  const allTables = useSpreadsheetStore((state) => state.tables);
  const removeTable = useSpreadsheetStore((state) => state.removeTable);
  const renameTable = useSpreadsheetStore((state) => state.renameTable);
  const setTableColumnTotal = useSpreadsheetStore((state) => state.setTableColumnTotal);
  const setTableTotalRow = useSpreadsheetStore((state) => state.setTableTotalRow);

  const { activeTable, activeTableColumnIndex } = useMemo(() => {
    if (editingCell) return { activeTable: null, activeTableColumnIndex: -1 };
    const table = findActiveTable(
      Object.values(allTables).filter((table) => table.sheetId === activeSheetId),
      activeSheetId,
      activeCell,
    );
    if (!table) return { activeTable: null, activeTableColumnIndex: -1 };

    const leftCol = Math.min(table.range.start.col, table.range.end.col);
    return {
      activeTable: table,
      activeTableColumnIndex: activeCell.col - leftCol,
    };
  }, [activeCell, activeSheetId, allTables, editingCell]);

  return {
    activeTable,
    activeTableColumnIndex,
    removeTable,
    renameTable,
    setTableColumnTotal,
    setTableTotalRow,
  };
}
