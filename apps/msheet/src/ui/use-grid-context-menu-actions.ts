import { useMemo } from "react";
import type { GridContextMenuActions } from "./grid-context-menu-types";
import { useGridCommandStoreBridge } from "./use-grid-command-store-bridge";

export function useGridContextMenuActions(): GridContextMenuActions {
  const commands = useGridCommandStoreBridge();

  return useMemo(
    () => ({
      onClearAll: commands.clearSelectedAll,
      onClearContent: commands.clearSelectedCells,
      onClearFilter: commands.clearFilter,
      onClearFormatting: commands.clearSelectedFormatting,
      onCopy: commands.copy,
      onCreateFilter: commands.createFilterFromSelection,
      onCut: commands.cut,
      onDeleteColumns: commands.deleteColumns,
      onDeleteRows: commands.deleteRows,
      onDeleteTableColumns: commands.deleteTableColumns,
      onDeleteTableRows: commands.deleteTableRows,
      onFilterByCellValue: commands.filterBySelectedCellValue,
      onHideColumns: commands.hideColumns,
      onHideRows: commands.hideRows,
      onInsertClipboardCells: commands.insertClipboardCells,
      onInsertColumnsLeft: commands.insertColumnsLeft,
      onInsertColumnsRight: commands.insertColumnsRight,
      onInsertRowsAbove: commands.insertRowsAbove,
      onInsertRowsBelow: commands.insertRowsBelow,
      onInsertTableColumnsLeft: commands.insertTableColumnsLeft,
      onInsertTableColumnsRight: commands.insertTableColumnsRight,
      onInsertTableRowsAbove: commands.insertTableRowsAbove,
      onInsertTableRowsBelow: commands.insertTableRowsBelow,
      onPaste: commands.paste,
      onPasteSpecial: commands.pasteSpecial,
      onShowHiddenColumns: commands.showHiddenColumns,
      onShowHiddenRows: commands.showHiddenRows,
    }),
    [commands],
  );
}
