import { useCallback, useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { gridInteractionController } from "./grid-interaction-controller";
import type { SpreadsheetTable } from "./spreadsheet-ui-session";
import { useGridFocusReturn } from "./use-grid-focus-return";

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
  const rawRemoveTable = useSpreadsheetStore((state) => state.removeTable);
  const rawRemoveTableDuplicates = useSpreadsheetStore((state) => state.removeTableDuplicates);
  const renameTable = useSpreadsheetStore((state) => state.renameTable);
  const rawSortTableByColumns = useSpreadsheetStore((state) => state.sortTableByColumns);
  const rawSetTableTotalRow = useSpreadsheetStore((state) => state.setTableTotalRow);
  const rawSetTableStyleOptions = useSpreadsheetStore((state) => state.setTableStyleOptions);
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
      const result = rawRemoveTable(...args);
      if (result) returnFocusToGrid();
      return result;
    },
    [rawRemoveTable, returnFocusToGrid],
  );
  const removeTableDuplicates = useCallback<ToolbarTableStoreBridge["removeTableDuplicates"]>(
    (...args) => {
      const result = rawRemoveTableDuplicates(...args);
      if (result) returnFocusToGrid();
      return result;
    },
    [rawRemoveTableDuplicates, returnFocusToGrid],
  );
  const sortTableByColumns = useCallback<ToolbarTableStoreBridge["sortTableByColumns"]>(
    (...args) => {
      const result = rawSortTableByColumns(...args);
      if (result) returnFocusToGrid();
      return result;
    },
    [rawSortTableByColumns, returnFocusToGrid],
  );
  const setTableTotalRow = useCallback<ToolbarTableStoreBridge["setTableTotalRow"]>(
    (...args) => {
      const result = rawSetTableTotalRow(...args);
      returnFocusToGrid();
      return result;
    },
    [rawSetTableTotalRow, returnFocusToGrid],
  );
  const setTableStyleOptions = useCallback<ToolbarTableStoreBridge["setTableStyleOptions"]>(
    (...args) => {
      const result = rawSetTableStyleOptions(...args);
      returnFocusToGrid();
      return result;
    },
    [rawSetTableStyleOptions, returnFocusToGrid],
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
