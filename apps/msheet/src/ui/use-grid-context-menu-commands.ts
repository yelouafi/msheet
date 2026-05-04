import { useMemo } from "react";
import type { GridContextMenuCommands } from "./GridContextMenu";
import { useGridCommandStoreBridge } from "./use-grid-command-store-bridge";

export function useGridContextMenuCommands(): GridContextMenuCommands {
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
      onFilterByCellValue: commands.filterBySelectedCellValue,
      onHideColumns: commands.hideColumns,
      onHideRows: commands.hideRows,
      onInsertColumnsLeft: commands.insertColumnsLeft,
      onInsertColumnsRight: commands.insertColumnsRight,
      onInsertRowsAbove: commands.insertRowsAbove,
      onInsertRowsBelow: commands.insertRowsBelow,
      onPaste: commands.paste,
      onPasteSpecial: commands.pasteSpecial,
      onShowHiddenColumns: commands.showHiddenColumns,
      onShowHiddenRows: commands.showHiddenRows,
    }),
    [commands],
  );
}
