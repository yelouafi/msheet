import type { SpreadsheetStore } from "./spreadsheet-store-types";
import { session } from "./spreadsheet-runtime";

type SpreadsheetStoreStructureActions = Pick<
  SpreadsheetStore,
  | "addSheet"
  | "removeSheet"
  | "renameSheet"
  | "setActiveSheet"
  | "setColumnWidth"
  | "setRowHeight"
  | "hideRows"
  | "showHiddenRows"
  | "hideColumns"
  | "showHiddenColumns"
  | "insertRowsAbove"
  | "insertRowsBelow"
  | "deleteRows"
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
