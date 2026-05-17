import { useCallback, useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  removeTable as removeTableCommand,
  removeTableDuplicates as removeTableDuplicatesCommand,
  renameTable,
  setTableStyleOptions as setTableStyleOptionsCommand,
  setTableTotalRow as setTableTotalRowCommand,
  sortTableByColumns as sortTableByColumnsCommand,
} from "../store/toolbar-table-model";
import { gridInteractionController } from "./spreadsheet-ui-renderer";
import type { SpreadsheetTable } from "./spreadsheet-ui-session";
import { useGridFocusReturn } from "./use-grid-focus-return";

export interface ToolbarTableStoreBridge {
  activeTable: SpreadsheetTable | null;
  removeTable: typeof removeTableCommand;
  removeTableDuplicates: typeof removeTableDuplicatesCommand;
  renameTable: typeof renameTable;
  sortTableByColumns: typeof sortTableByColumnsCommand;
  setTableTotalRow: typeof setTableTotalRowCommand;
  setTableStyleOptions: typeof setTableStyleOptionsCommand;
}

export function useToolbarTableStoreBridge(): ToolbarTableStoreBridge {
  const activeCell = useSpreadsheetStore((state) => state.selection.activeCell);
  const activeSheetId = useSpreadsheetStore((state) => state.activeSheetId);
  const editingCell = useSpreadsheetStore((state) => state.editingCell);
  const allTables = useSpreadsheetStore((state) => state.tables);
  const returnFocusToGrid = useGridFocusReturn();

  const activeTable = useMemo(() => {
    if (editingCell) return null;
    return gridInteractionController.findActiveTable(
      Object.values(allTables).filter((table) => table.sheetId === activeSheetId),
      activeSheetId,
      activeCell,
    );
  }, [activeCell, activeSheetId, allTables, editingCell]);
  const removeTable = useCallback<ToolbarTableStoreBridge["removeTable"]>(
    (...args) => {
      const result = removeTableCommand(...args);
      if (result) returnFocusToGrid();
      return result;
    },
    [returnFocusToGrid],
  );
  const removeTableDuplicates = useCallback<ToolbarTableStoreBridge["removeTableDuplicates"]>(
    (...args) => {
      const result = removeTableDuplicatesCommand(...args);
      if (result) returnFocusToGrid();
      return result;
    },
    [returnFocusToGrid],
  );
  const sortTableByColumns = useCallback<ToolbarTableStoreBridge["sortTableByColumns"]>(
    (...args) => {
      const result = sortTableByColumnsCommand(...args);
      if (result) returnFocusToGrid();
      return result;
    },
    [returnFocusToGrid],
  );
  const setTableTotalRow = useCallback<ToolbarTableStoreBridge["setTableTotalRow"]>(
    (...args) => {
      const result = setTableTotalRowCommand(...args);
      returnFocusToGrid();
      return result;
    },
    [returnFocusToGrid],
  );
  const setTableStyleOptions = useCallback<ToolbarTableStoreBridge["setTableStyleOptions"]>(
    (...args) => {
      const result = setTableStyleOptionsCommand(...args);
      returnFocusToGrid();
      return result;
    },
    [returnFocusToGrid],
  );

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
