import type { SpreadsheetStore } from "./spreadsheet-store-types";
import { engine, interaction, session } from "./spreadsheet-runtime";

type SpreadsheetStoreCellActions = Pick<
  SpreadsheetStore,
  | "setCellInput"
  | "setDateOrderPreference"
  | "setSettings"
  | "selectNamedRange"
  | "resizeTable"
  | "setTableColumnTotal"
  | "setActiveCell"
  | "setSelection"
  | "addSelectionRange"
  | "extendSelection"
  | "autofillSelectionTo"
  | "getActiveSheet"
  | "getCellData"
>;

export function createSpreadsheetStoreCellActions(
  hideClipboardOverlay: () => void,
): SpreadsheetStoreCellActions {
  return {
    setCellInput: (row, col, input) => {
      engine.setCellInput(session.getState().activeSheetId, row, col, input);
      hideClipboardOverlay();
    },
    setDateOrderPreference: (value) => {
      engine.setDateOrderPreference(value);
      hideClipboardOverlay();
    },
    setSettings: (settings) => {
      engine.setSettings(settings);
      hideClipboardOverlay();
    },
    selectNamedRange: (name) => {
      const selected = session.selectNamedRange(name);
      if (!selected) return false;
      interaction.focusGrid();
      hideClipboardOverlay();
      return true;
    },
    resizeTable: (tableIdOrName, bounds) => {
      const table = session.resizeTable(tableIdOrName, bounds);
      if (table) {
        interaction.focusGrid();
        hideClipboardOverlay();
      }
      return table;
    },
    setTableColumnTotal: (tableIdOrName, columnIdOrIndex, totalFunction) => {
      const table = session.setTableColumnTotal(tableIdOrName, columnIdOrIndex, totalFunction);
      if (table) {
        interaction.focusGrid();
        hideClipboardOverlay();
      }
      return table;
    },
    setActiveCell: (coord) => {
      session.setActiveCell(coord);
      interaction.focusGrid();
    },
    setSelection: (anchor, extent) => {
      session.setSelection(anchor, extent);
    },
    addSelectionRange: (anchor, extent) => {
      session.addSelectionRange(anchor, extent);
    },
    extendSelection: (extent) => {
      session.extendSelection(extent);
    },
    autofillSelectionTo: (coord) => {
      session.autofillSelectionTo(coord);
      hideClipboardOverlay();
    },
    getActiveSheet: () => session.getActiveSheet(),
    getCellData: (sheetId, row, col) => session.getCellData(sheetId, row, col),
  };
}
