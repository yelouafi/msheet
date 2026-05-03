import { create } from "zustand";
import {
  attachSpreadsheetRuntimeListeners,
  composeSpreadsheetRuntimeSnapshot,
  engine,
  interaction,
  resetSpreadsheetRuntime,
  session,
} from "./spreadsheet-runtime";
import type {
  SpreadsheetStore,
  SpreadsheetStoreRuntimeOptions,
  SpreadsheetStoreSnapshot,
} from "./spreadsheet-store-types";
import { createSpreadsheetStoreConditionalFormatActions } from "./spreadsheet-store-conditional-format-actions";
import { createSpreadsheetStoreEditingActions } from "./spreadsheet-store-editing-actions";
import { createSpreadsheetStoreFilterActions } from "./spreadsheet-store-filter-actions";
import { loadPersistedDisplayLanguage, savePersistedDisplayLanguage } from "./display-language-persistence";
import { normalizeDisplayLanguageSetting } from "../ui/display-language";

let displayLanguageSetting = loadPersistedDisplayLanguage();

let syncStoreState: ((partial: Partial<SpreadsheetStore>) => void) | null = null;

function composeStoreState(): SpreadsheetStoreSnapshot {
  return {
    ...composeSpreadsheetRuntimeSnapshot(),
    displayLanguage: displayLanguageSetting,
  };
}

function attachStoreRuntimeListeners(set: (partial: Partial<SpreadsheetStore>) => void) {
  attachSpreadsheetRuntimeListeners((snapshot) => {
    set({
      ...snapshot,
      displayLanguage: displayLanguageSetting,
    });
  });
}

export function resetSpreadsheetStore(options: SpreadsheetStoreRuntimeOptions = {}): void {
  displayLanguageSetting = options.displayLanguage === undefined
    ? loadPersistedDisplayLanguage()
    : normalizeDisplayLanguageSetting(options.displayLanguage);
  resetSpreadsheetRuntime({
    persistence: options.persistence ?? null,
    rows: options.rows,
    cols: options.cols,
    locale: options.locale,
    functionLanguage: options.functionLanguage,
    dateOrderPreference: options.dateOrderPreference,
    decimalSeparator: options.decimalSeparator,
    thousandsSeparator: options.thousandsSeparator,
    currencySymbol: options.currencySymbol,
  });

  if (syncStoreState) {
    attachStoreRuntimeListeners(syncStoreState);
    useSpreadsheetStore.setState({
      ...composeStoreState(),
      formulaAutocompleteIndex: -1,
      formulaSignatureOptionIndex: -1,
      showClipboardOverlay: false,
      conditionalFormatInputRefs: [],
    });
  }
}

// ---------------------------------------------------------------------------
// Zustand store — thin wrapper that syncs from engine state
// ---------------------------------------------------------------------------
export const useSpreadsheetStore = create<SpreadsheetStore>((set, _get) => {
  syncStoreState = set;
  attachStoreRuntimeListeners(set);

  const hideClipboardOverlay = () => set({ showClipboardOverlay: false });
  const showClipboardOverlay = () => set({ showClipboardOverlay: true });

  return {
    // Compose current document, session, and interaction state explicitly.
    ...composeStoreState(),
    showClipboardOverlay: false,
    formulaAutocompleteIndex: -1,
    formulaSignatureOptionIndex: -1,
    conditionalFormatInputRefs: [],

    // Delegate every action to engine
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
    setDisplayLanguage: (value) => {
      displayLanguageSetting = normalizeDisplayLanguageSetting(value);
      savePersistedDisplayLanguage(displayLanguageSetting);
      set({ displayLanguage: displayLanguageSetting });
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
    ...createSpreadsheetStoreConditionalFormatActions(hideClipboardOverlay),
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
    ...createSpreadsheetStoreEditingActions({
      set,
      get: _get,
      hideClipboardOverlay,
    }),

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
    ...createSpreadsheetStoreFilterActions(hideClipboardOverlay),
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

    copy: () => {
      session.copy();
      showClipboardOverlay();
    },
    cut: () => {
      session.cut();
      showClipboardOverlay();
    },
    paste: () => {
      session.paste();
      hideClipboardOverlay();
    },
    dismissClipboardOverlay: () => hideClipboardOverlay(),
    copySelectionAsTSV: () => session.copySelectionAsTSV(),
    getClipboardPayload: () => session.getClipboardPayload(),
    pasteText: (text) => {
      session.pasteText(text);
      hideClipboardOverlay();
    },
    pasteClipboardPayload: (payload) => {
      session.pasteClipboardPayload(payload);
      hideClipboardOverlay();
    },
    pasteSpecial: (mode) => {
      session.pasteSpecial(mode);
      hideClipboardOverlay();
    },

    undo: () => {
      session.undo();
      hideClipboardOverlay();
    },
    redo: () => {
      session.redo();
      hideClipboardOverlay();
    },

    getActiveSheet: () => session.getActiveSheet(),
    getCellData: (sheetId, row, col) => session.getCellData(sheetId, row, col),
  };
});
