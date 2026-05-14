import type { SpreadsheetStore } from "./spreadsheet-store-types";
import { engine, interaction, session } from "./spreadsheet-runtime";

type SpreadsheetStoreCellActions = Pick<
  SpreadsheetStore,
  | "setCellInput"
  | "setDateOrderPreference"
  | "setSettings"
  | "rememberCustomColor"
  | "defineNamedRange"
  | "selectNamedRange"
  | "createTableFromReference"
  | "resizeTable"
  | "setTableTotalRow"
  | "setTableColumnTotal"
  | "dispatchTableTotalRowCommand"
  | "setTableStyleOptions"
  | "renameTable"
  | "removeTable"
  | "removeTableDuplicates"
  | "sortTableByColumns"
  | "goTo"
  | "goToSpecial"
  | "findAll"
  | "findNext"
  | "replaceMatch"
  | "replaceNext"
  | "replaceAll"
  | "selectFindMatch"
  | "clearSelectedCells"
  | "clearSelectedFormatting"
  | "clearSelectedAll"
  | "formatSelectedCells"
  | "setNextBorderColor"
  | "setNextBorderWidth"
  | "setNextBorderLineStyle"
  | "applyBorderPreset"
  | "mergeSelectedCells"
  | "mergeSelectedCellsHorizontally"
  | "mergeSelectedCellsVertically"
  | "splitSelectedCells"
  | "setActiveCell"
  | "setSelection"
  | "addSelectionRange"
  | "extendSelection"
  | "autofillSelectionTo"
  | "getCreateTableRangeLabel"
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
    rememberCustomColor: (color) => {
      engine.rememberCustomColor(color);
      hideClipboardOverlay();
    },
    defineNamedRange: (name) => {
      const defined = session.defineNamedRange(name);
      if (defined) {
        hideClipboardOverlay();
      }
      return defined;
    },
    selectNamedRange: (name) => {
      const selected = session.selectNamedRange(name);
      if (!selected) return false;
      interaction.focusGrid();
      hideClipboardOverlay();
      return true;
    },
    createTableFromReference: (reference, hasHeaders) => {
      const result = session.createTableFromReference(reference, { hasHeaders });
      if (result.ok) {
        interaction.focusGrid();
        hideClipboardOverlay();
      }
      return result;
    },
    resizeTable: (tableIdOrName, bounds) => {
      const table = session.resizeTable(tableIdOrName, bounds);
      if (table) {
        interaction.focusGrid();
        hideClipboardOverlay();
      }
      return table;
    },
    setTableTotalRow: (tableIdOrName, showTotals) => {
      const table = session.setTableTotalRow(tableIdOrName, showTotals);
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
    dispatchTableTotalRowCommand: (command) => {
      const table = session.executeTableTotalRowCommand(command);
      if (table) {
        interaction.focusGrid();
        hideClipboardOverlay();
      }
      return table;
    },
    setTableStyleOptions: (tableIdOrName, options) => {
      const table = session.setTableStyleOptions(tableIdOrName, options);
      if (table) {
        interaction.focusGrid();
        hideClipboardOverlay();
      }
      return table;
    },
    renameTable: (tableIdOrName, name) => {
      const renamed = session.renameTable(tableIdOrName, name);
      if (renamed) {
        hideClipboardOverlay();
      }
      return renamed;
    },
    removeTable: (tableIdOrName) => {
      const removed = session.removeTable(tableIdOrName);
      if (removed) {
        interaction.focusGrid();
        hideClipboardOverlay();
      }
      return removed;
    },
    removeTableDuplicates: (tableIdOrName, columnIndexes) => {
      const result = session.removeTableDuplicates(tableIdOrName, columnIndexes);
      if (result && result.removedRowCount > 0) {
        interaction.focusGrid();
        hideClipboardOverlay();
      }
      return result;
    },
    sortTableByColumns: (tableIdOrName, sortKeys) => {
      const result = session.sortTableByColumns(tableIdOrName, sortKeys);
      if (result) {
        interaction.focusGrid();
        hideClipboardOverlay();
      }
      return result;
    },
    goTo: (target) => {
      const result = session.goTo(target);
      if (result.ok) {
        interaction.focusGrid();
        hideClipboardOverlay();
      }
      return result;
    },
    goToSpecial: (kind, options) => {
      const result = session.goToSpecial(kind, options);
      if (result.ok) {
        interaction.focusGrid();
        hideClipboardOverlay();
      }
      return result;
    },
    findAll: (options) => session.findAll(options),
    findNext: (options) => {
      const result = session.findNext(options);
      if (result.ok) {
        hideClipboardOverlay();
      }
      return result;
    },
    replaceNext: (options) => {
      const result = session.replaceNext(options);
      if (result.ok) {
        hideClipboardOverlay();
      }
      return result;
    },
    replaceMatch: (match, options) => {
      const result = session.replaceMatch(match, options);
      if (result.ok) {
        hideClipboardOverlay();
      }
      return result;
    },
    replaceAll: (options) => {
      const result = session.replaceAll(options);
      if (result.ok) {
        hideClipboardOverlay();
      }
      return result;
    },
    selectFindMatch: (match) => {
      const selected = session.selectFindMatch(match);
      if (selected) {
        hideClipboardOverlay();
      }
      return selected;
    },
    clearSelectedCells: () => {
      session.clearSelection();
      hideClipboardOverlay();
    },
    clearSelectedFormatting: () => {
      session.clearSelectedFormatting();
      hideClipboardOverlay();
    },
    clearSelectedAll: () => {
      session.clearSelectedAll();
      hideClipboardOverlay();
    },
    formatSelectedCells: (format) => {
      session.formatSelectedCells(format);
      hideClipboardOverlay();
    },
    setNextBorderColor: (color) => {
      session.setNextBorderColor(color);
      hideClipboardOverlay();
    },
    setNextBorderWidth: (width) => {
      session.setNextBorderWidth(width);
      hideClipboardOverlay();
    },
    setNextBorderLineStyle: (lineStyle) => {
      session.setNextBorderLineStyle(lineStyle);
      hideClipboardOverlay();
    },
    applyBorderPreset: (preset) => {
      session.applyBorderPreset(preset);
      hideClipboardOverlay();
    },
    mergeSelectedCells: () => {
      session.mergeSelection();
      hideClipboardOverlay();
    },
    mergeSelectedCellsHorizontally: () => {
      session.mergeSelection("horizontal");
      hideClipboardOverlay();
    },
    mergeSelectedCellsVertically: () => {
      session.mergeSelection("vertical");
      hideClipboardOverlay();
    },
    splitSelectedCells: () => {
      session.splitSelection();
      hideClipboardOverlay();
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
    getCreateTableRangeLabel: () => session.getCreateTableRangeLabel(),
    getActiveSheet: () => session.getActiveSheet(),
    getCellData: (sheetId, row, col) => session.getCellData(sheetId, row, col),
  };
}
