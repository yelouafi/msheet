import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { findActiveTable } from "./table-resize-overlay-model";
import type { SpreadsheetTable } from "./spreadsheet-ui-session";

type SpreadsheetStoreState = ReturnType<typeof useSpreadsheetStore.getState>;

export interface ToolbarTableStoreBridge {
  activeTable: SpreadsheetTable | null;
  removeTable: SpreadsheetStoreState["removeTable"];
  removeTableDuplicates: SpreadsheetStoreState["removeTableDuplicates"];
  renameTable: SpreadsheetStoreState["renameTable"];
  sortTableByColumns: SpreadsheetStoreState["sortTableByColumns"];
  setTableTotalRow: SpreadsheetStoreState["setTableTotalRow"];
  setTableStyleOptions: SpreadsheetStoreState["setTableStyleOptions"];
}

export function useToolbarTableStoreBridge(): ToolbarTableStoreBridge {
  const activeCell = useSpreadsheetStore((state) => state.selection.activeCell);
  const activeSheetId = useSpreadsheetStore((state) => state.activeSheetId);
  const editingCell = useSpreadsheetStore((state) => state.editingCell);
  const allTables = useSpreadsheetStore((state) => state.tables);
  const removeTable = useSpreadsheetStore((state) => state.removeTable);
  const removeTableDuplicates = useSpreadsheetStore((state) => state.removeTableDuplicates);
  const renameTable = useSpreadsheetStore((state) => state.renameTable);
  const sortTableByColumns = useSpreadsheetStore((state) => state.sortTableByColumns);
  const setTableTotalRow = useSpreadsheetStore((state) => state.setTableTotalRow);
  const setTableStyleOptions = useSpreadsheetStore((state) => state.setTableStyleOptions);

  const activeTable = useMemo(() => {
    if (editingCell) return null;
    return findActiveTable(
      Object.values(allTables).filter((table) => table.sheetId === activeSheetId),
      activeSheetId,
      activeCell,
    );
  }, [activeCell, activeSheetId, allTables, editingCell]);

  return {
    activeTable,
    removeTable,
    removeTableDuplicates,
    renameTable,
    sortTableByColumns,
    setTableTotalRow,
    setTableStyleOptions,
  };
}
