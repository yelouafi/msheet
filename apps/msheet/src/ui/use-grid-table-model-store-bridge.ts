import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { GridFrameTableModel } from "./spreadsheet-ui-renderer";

export function useGridTableModelStoreBridge(): GridFrameTableModel {
  const activeCell = useSpreadsheetStore((state) => state.selection.activeCell);
  const activeSheetId = useSpreadsheetStore((state) => state.activeSheetId);
  const editingCell = useSpreadsheetStore((state) => state.editingCell);
  const allTables = useSpreadsheetStore((state) => state.tables);
  const tables = useMemo(
    () => Object.values(allTables).filter((table) => table.sheetId === activeSheetId),
    [activeSheetId, allTables],
  );

  return useMemo(
    () => ({
      activeCell,
      activeSheetId,
      editingCell,
      tables,
    }),
    [activeCell, activeSheetId, editingCell, tables],
  );
}
