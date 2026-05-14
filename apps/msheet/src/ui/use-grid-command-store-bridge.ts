import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  executeCopyCommand,
  executeCutCommand,
  executePasteCommand,
} from "./clipboard-commands";
import type { GridContextMenuCommand } from "./grid-context-menu-types";
import type { SpreadsheetPasteSpecialMode } from "./spreadsheet-ui-session";

function dispatchGridContextMenuCommand(command: GridContextMenuCommand): void {
  const state = useSpreadsheetStore.getState();

  switch (command.kind) {
    case "clearAll":
      state.clearSelectedAll();
      return;
    case "clearContent":
      state.clearSelectedCells();
      return;
    case "clearFilter":
      state.clearRangeFilters();
      return;
    case "clearFormatting":
      state.clearSelectedFormatting();
      return;
    case "copy":
      executeCopyCommand(state);
      return;
    case "createFilter":
      state.createRangeFilterFromSelection();
      return;
    case "cut":
      executeCutCommand(state);
      return;
    case "deleteColumns":
      state.deleteColumns();
      return;
    case "deleteRows":
      state.deleteRows();
      return;
    case "deleteTableColumns":
      state.deleteTableColumns();
      return;
    case "deleteTableRows":
      state.deleteTableRows();
      return;
    case "filterByCellValue":
      state.filterBySelectedCellValue();
      return;
    case "hideColumns":
      state.hideColumns();
      return;
    case "hideRows":
      state.hideRows();
      return;
    case "insertClipboardCells":
      state.insertClipboardCells(command.shift);
      return;
    case "insertColumnsLeft":
      state.insertColumnsLeft();
      return;
    case "insertColumnsRight":
      state.insertColumnsRight();
      return;
    case "insertRowsAbove":
      state.insertRowsAbove();
      return;
    case "insertRowsBelow":
      state.insertRowsBelow();
      return;
    case "insertTableColumnsLeft":
      state.insertTableColumnsLeft();
      return;
    case "insertTableColumnsRight":
      state.insertTableColumnsRight();
      return;
    case "insertTableRowsAbove":
      state.insertTableRowsAbove();
      return;
    case "insertTableRowsBelow":
      state.insertTableRowsBelow();
      return;
    case "paste":
      executePasteCommand(state);
      return;
    case "pasteSpecial":
      state.pasteSpecial(command.mode);
      return;
    case "showHiddenColumns":
      state.showHiddenColumns();
      return;
    case "showHiddenRows":
      state.showHiddenRows();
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
