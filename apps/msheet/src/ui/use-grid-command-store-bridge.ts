import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  executeGridContextMenuCommand,
  getGridContextMenuClipboardState,
  getGridContextMenuClipboardText,
  pasteGridContextMenuInternalClipboard,
  pasteGridContextMenuText,
} from "../store/grid-context-menu-command";
import {
  executeCopyCommand,
  executeCutCommand,
  executePasteCommand,
  writeTextToBrowserClipboard,
} from "./clipboard-commands";
import type { GridContextMenuCommand } from "./grid-context-menu-types";
import type { SpreadsheetPasteSpecialMode } from "./spreadsheet-ui-session";

function dispatchGridContextMenuCommand(command: GridContextMenuCommand): void {
  const handled = executeGridContextMenuCommand(command);

  switch (command.kind) {
    case "copy":
    case "cut":
      if (handled) {
        writeTextToBrowserClipboard(getGridContextMenuClipboardText());
      }
      return;
    case "paste":
      if (!handled) {
        const state = getGridContextMenuClipboardState();
        executePasteCommand({
          clipboard: state.clipboard,
          clipboardMode: state.clipboardMode,
          paste: pasteGridContextMenuInternalClipboard,
          pasteText: pasteGridContextMenuText,
        });
      }
      return;
    default:
      return;
  }
}

export function useGridCommandStoreBridge() {
  return useMemo(
    () => ({
      clearFilter: () => useSpreadsheetStore.getState().clearRangeFilters(),
      clearSelectedAll: () => useSpreadsheetStore.getState().clearSelectedAll(),
      clearSelectedCells: () => useSpreadsheetStore.getState().clearSelectedCells(),
      clearSelectedFormatting: () => useSpreadsheetStore.getState().clearSelectedFormatting(),
      copy: () => executeCopyCommand(useSpreadsheetStore.getState()),
      createFilterFromSelection: () => useSpreadsheetStore.getState().createRangeFilterFromSelection(),
      cut: () => executeCutCommand(useSpreadsheetStore.getState()),
      deleteColumns: () => useSpreadsheetStore.getState().deleteColumns(),
      deleteRows: () => useSpreadsheetStore.getState().deleteRows(),
      deleteTableColumns: () => useSpreadsheetStore.getState().deleteTableColumns(),
      deleteTableRows: () => useSpreadsheetStore.getState().deleteTableRows(),
      dispatchGridContextMenuCommand,
      filterBySelectedCellValue: () => useSpreadsheetStore.getState().filterBySelectedCellValue(),
      hideColumns: () => useSpreadsheetStore.getState().hideColumns(),
      hideRows: () => useSpreadsheetStore.getState().hideRows(),
      insertColumnsLeft: () => useSpreadsheetStore.getState().insertColumnsLeft(),
      insertColumnsRight: () => useSpreadsheetStore.getState().insertColumnsRight(),
      insertClipboardCells: (shift: "down" | "right") => (
        useSpreadsheetStore.getState().insertClipboardCells(shift)
      ),
      insertRowsAbove: () => useSpreadsheetStore.getState().insertRowsAbove(),
      insertRowsBelow: () => useSpreadsheetStore.getState().insertRowsBelow(),
      insertTableColumnsLeft: () => useSpreadsheetStore.getState().insertTableColumnsLeft(),
      insertTableColumnsRight: () => useSpreadsheetStore.getState().insertTableColumnsRight(),
      insertTableRowsAbove: () => useSpreadsheetStore.getState().insertTableRowsAbove(),
      insertTableRowsBelow: () => useSpreadsheetStore.getState().insertTableRowsBelow(),
      paste: () => executePasteCommand(useSpreadsheetStore.getState()),
      pasteSpecial: (mode: SpreadsheetPasteSpecialMode) => (
        useSpreadsheetStore.getState().pasteSpecial(mode)
      ),
      showHiddenColumns: () => useSpreadsheetStore.getState().showHiddenColumns(),
      showHiddenRows: () => useSpreadsheetStore.getState().showHiddenRows(),
    }),
    [],
  );
}
