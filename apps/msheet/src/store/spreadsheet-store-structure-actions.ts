import type { SpreadsheetStore } from "./spreadsheet-store-types";
import { session } from "./spreadsheet-runtime";

type SpreadsheetStoreStructureActions = Pick<
  SpreadsheetStore,
  | "addSheet"
  | "removeSheet"
  | "renameSheet"
  | "setActiveSheet"
  | "freezeTopRow"
  | "freezeFirstColumn"
  | "freezePanesAtActiveCell"
  | "unfreezePanes"
  | "setColumnWidth"
  | "setRowHeight"
  | "hideRows"
  | "showHiddenRows"
  | "hideColumns"
  | "showHiddenColumns"
  | "canEditActiveTableRows"
  | "canEditActiveTableColumns"
  | "insertRowsAbove"
  | "insertRowsBelow"
  | "deleteRows"
  | "insertTableRowsAbove"
  | "insertTableRowsBelow"
  | "deleteTableRows"
  | "insertTableColumnsLeft"
  | "insertTableColumnsRight"
  | "deleteTableColumns"
  | "insertColumnsLeft"
  | "insertColumnsRight"
  | "deleteColumns"
>;

export function createSpreadsheetStoreStructureActions(
  hideClipboardOverlay: () => void,
): SpreadsheetStoreStructureActions {
  return {
    addSheet: () => {
      session.addSheet();
      hideClipboardOverlay();
    },
    removeSheet: (sheetId) => {
      session.removeSheet(sheetId);
      hideClipboardOverlay();
    },
    renameSheet: (sheetId, name) => {
      session.renameSheet(sheetId, name);
      hideClipboardOverlay();
    },
    setActiveSheet: (sheetId) => {
      session.setActiveSheet(sheetId);
    },
    freezeTopRow: () => {
      const changed = session.freezeTopRow();
      if (changed) hideClipboardOverlay();
      return changed;
    },
    freezeFirstColumn: () => {
      const changed = session.freezeFirstColumn();
      if (changed) hideClipboardOverlay();
      return changed;
    },
    freezePanesAtActiveCell: () => {
      const changed = session.freezePanesAtActiveCell();
      if (changed) hideClipboardOverlay();
      return changed;
    },
    unfreezePanes: () => {
      const changed = session.unfreezePanes();
      if (changed) hideClipboardOverlay();
      return changed;
    },
    setColumnWidth: (col, width) => {
      session.setColumnWidth(col, width);
      hideClipboardOverlay();
    },
    setRowHeight: (row, height) => {
      session.setRowHeight(row, height);
      hideClipboardOverlay();
    },
    hideRows: () => {
      session.hideRows();
      hideClipboardOverlay();
    },
    showHiddenRows: () => {
      session.showHiddenRows();
      hideClipboardOverlay();
    },
    hideColumns: () => {
      session.hideColumns();
      hideClipboardOverlay();
    },
    showHiddenColumns: () => {
      session.showHiddenColumns();
      hideClipboardOverlay();
    },
    canEditActiveTableRows: () => session.canEditActiveTableRows(),
    canEditActiveTableColumns: () => session.canEditActiveTableColumns(),
    insertRowsAbove: () => {
      session.insertRowsAbove();
      hideClipboardOverlay();
    },
    insertRowsBelow: () => {
      session.insertRowsBelow();
      hideClipboardOverlay();
    },
    deleteRows: () => {
      session.deleteRows();
      hideClipboardOverlay();
    },
    insertTableRowsAbove: () => {
      session.insertTableRowsAbove();
      hideClipboardOverlay();
    },
    insertTableRowsBelow: () => {
      session.insertTableRowsBelow();
      hideClipboardOverlay();
    },
    deleteTableRows: () => {
      session.deleteTableRows();
      hideClipboardOverlay();
    },
    insertTableColumnsLeft: () => {
      session.insertTableColumnsLeft();
      hideClipboardOverlay();
    },
    insertTableColumnsRight: () => {
      session.insertTableColumnsRight();
      hideClipboardOverlay();
    },
    deleteTableColumns: () => {
      session.deleteTableColumns();
      hideClipboardOverlay();
    },
    insertColumnsLeft: () => {
      session.insertColumnsLeft();
      hideClipboardOverlay();
    },
    insertColumnsRight: () => {
      session.insertColumnsRight();
      hideClipboardOverlay();
    },
    deleteColumns: () => {
      session.deleteColumns();
      hideClipboardOverlay();
    },
  };
}
