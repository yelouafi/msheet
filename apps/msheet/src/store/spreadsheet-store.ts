import { create } from "zustand";
import {
  attachSpreadsheetRuntimeListeners,
  composeSpreadsheetRuntimeSnapshot,
  initializeSpreadsheetRuntime,
  resetSpreadsheetRuntime,
} from "./spreadsheet-runtime";
import type {
  SpreadsheetStore,
  SpreadsheetStoreRuntimeOptions,
  SpreadsheetStoreSnapshot,
} from "./spreadsheet-store-types";
import { createSpreadsheetStoreCellActions } from "./spreadsheet-store-cell-actions";
import { createSpreadsheetStoreClipboardActions } from "./spreadsheet-store-clipboard-actions";
import { createSpreadsheetStoreConditionalFormatActions } from "./spreadsheet-store-conditional-format-actions";
import { createSpreadsheetStoreEditingActions } from "./spreadsheet-store-editing-actions";
import { createSpreadsheetStoreFilterActions } from "./spreadsheet-store-filter-actions";
import { createSpreadsheetStoreStructureActions } from "./spreadsheet-store-structure-actions";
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

function syncStoreFromRuntime(): void {
  if (!syncStoreState) return;
  attachStoreRuntimeListeners(syncStoreState);
  useSpreadsheetStore.setState({
    ...composeStoreState(),
    formulaAutocompleteIndex: -1,
    formulaSignatureOptionIndex: -1,
    showClipboardOverlay: false,
    conditionalFormatInputRefs: [],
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
    formulaFunctionPacks: options.formulaFunctionPacks,
  });

  syncStoreFromRuntime();
}

export async function initializeSpreadsheetStore(options: SpreadsheetStoreRuntimeOptions = {}): Promise<void> {
  displayLanguageSetting = options.displayLanguage === undefined
    ? loadPersistedDisplayLanguage()
    : normalizeDisplayLanguageSetting(options.displayLanguage);
  const formulaHydration = initializeSpreadsheetRuntime({
    persistence: options.persistence,
    rows: options.rows,
    cols: options.cols,
    locale: options.locale,
    functionLanguage: options.functionLanguage,
    dateOrderPreference: options.dateOrderPreference,
    decimalSeparator: options.decimalSeparator,
    thousandsSeparator: options.thousandsSeparator,
    currencySymbol: options.currencySymbol,
    formulaFunctionPacks: options.formulaFunctionPacks,
  });
  syncStoreFromRuntime();
  await formulaHydration;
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

    setDisplayLanguage: (value) => {
      displayLanguageSetting = normalizeDisplayLanguageSetting(value);
      savePersistedDisplayLanguage(displayLanguageSetting);
      set({ displayLanguage: displayLanguageSetting });
      hideClipboardOverlay();
    },
    ...createSpreadsheetStoreCellActions(hideClipboardOverlay),
    ...createSpreadsheetStoreConditionalFormatActions(hideClipboardOverlay),
    ...createSpreadsheetStoreEditingActions({
      set,
      get: _get,
      hideClipboardOverlay,
    }),

    ...createSpreadsheetStoreStructureActions(hideClipboardOverlay),
    ...createSpreadsheetStoreFilterActions(hideClipboardOverlay),
    ...createSpreadsheetStoreClipboardActions({
      hideClipboardOverlay,
      showClipboardOverlay,
    }),
  };
});
