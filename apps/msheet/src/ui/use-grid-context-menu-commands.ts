import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { executeCopyCommand, executeCutCommand, executePasteCommand } from "./clipboard-commands";
import type { GridContextMenuCommands } from "./GridContextMenu";

export function useGridContextMenuCommands(): GridContextMenuCommands {
  return useMemo(
    () => ({
      onClearContent: () => useSpreadsheetStore.getState().clearSelectedCells(),
      onClearFormatting: () => useSpreadsheetStore.getState().clearSelectedFormatting(),
      onClearAll: () => useSpreadsheetStore.getState().clearSelectedAll(),
      onCreateFilter: () => useSpreadsheetStore.getState().createRangeFilterFromSelection(),
      onFilterByCellValue: () => useSpreadsheetStore.getState().filterBySelectedCellValue(),
      onClearFilter: () => useSpreadsheetStore.getState().clearRangeFilters(),
      onCopy: () => executeCopyCommand(useSpreadsheetStore.getState()),
      onCut: () => executeCutCommand(useSpreadsheetStore.getState()),
      onPaste: () => executePasteCommand(useSpreadsheetStore.getState()),
      onPasteSpecial: (mode) => useSpreadsheetStore.getState().pasteSpecial(mode),
      onHideRows: () => useSpreadsheetStore.getState().hideRows(),
      onShowHiddenRows: () => useSpreadsheetStore.getState().showHiddenRows(),
      onInsertRowsAbove: () => useSpreadsheetStore.getState().insertRowsAbove(),
      onInsertRowsBelow: () => useSpreadsheetStore.getState().insertRowsBelow(),
      onDeleteRows: () => useSpreadsheetStore.getState().deleteRows(),
      onHideColumns: () => useSpreadsheetStore.getState().hideColumns(),
      onShowHiddenColumns: () => useSpreadsheetStore.getState().showHiddenColumns(),
      onInsertColumnsLeft: () => useSpreadsheetStore.getState().insertColumnsLeft(),
      onInsertColumnsRight: () => useSpreadsheetStore.getState().insertColumnsRight(),
      onDeleteColumns: () => useSpreadsheetStore.getState().deleteColumns(),
    }),
    [],
  );
}
