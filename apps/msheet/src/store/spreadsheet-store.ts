import { create } from "zustand";
import {
  attachSpreadsheetRuntimeListeners,
  composeSpreadsheetRuntimeSnapshot,
  initializeSpreadsheetRuntime,
  resetSpreadsheetRuntime,
  session,
} from "./spreadsheet-runtime";
import type {
  SpreadsheetStore,
  SpreadsheetStoreRuntimeOptions,
  SpreadsheetStoreSnapshot,
} from "./spreadsheet-store-types";
import { createSpreadsheetStoreCellActions } from "./spreadsheet-store-cell-actions";
import { createSpreadsheetStoreClipboardActions } from "./spreadsheet-store-clipboard-actions";
import { createSpreadsheetStoreFilterActions } from "./spreadsheet-store-filter-actions";
import { createSpreadsheetStoreStructureActions } from "./spreadsheet-store-structure-actions";
import {
  getDisplayLanguage,
  resetDisplayLanguage,
  subscribeDisplayLanguage,
} from "./display-language-model";

let syncStoreState: ((partial: Partial<SpreadsheetStore>) => void) | null = null;
let detachStoreDisplayLanguageListener = () => {};

function composeStoreState(): SpreadsheetStoreSnapshot {
  return {
    ...composeSpreadsheetRuntimeSnapshot(),
    displayLanguage: getDisplayLanguage(),
  };
}

function attachStoreRuntimeListeners(set: (partial: Partial<SpreadsheetStore>) => void) {
  attachSpreadsheetRuntimeListeners((snapshot) => {
    set({
      ...snapshot,
      displayLanguage: getDisplayLanguage(),
    });
  });
  detachStoreDisplayLanguageListener();
  detachStoreDisplayLanguageListener = subscribeDisplayLanguage((displayLanguage) => {
    set({ displayLanguage });
  });
}

function syncStoreFromRuntime(): void {
  if (!syncStoreState) return;
  attachStoreRuntimeListeners(syncStoreState);
  useSpreadsheetStore.setState({
    ...composeStoreState(),
  });
}

export function resetSpreadsheetStore(options: SpreadsheetStoreRuntimeOptions = {}): void {
  resetDisplayLanguage(options.displayLanguage);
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
  resetDisplayLanguage(options.displayLanguage);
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
  const hideClipboardOverlay = () => session.dismissClipboardOverlay();

  return {
    // Compose current document, session, and interaction state explicitly.
    ...composeStoreState(),

    ...createSpreadsheetStoreCellActions(hideClipboardOverlay),

    ...createSpreadsheetStoreStructureActions(hideClipboardOverlay),
    ...createSpreadsheetStoreFilterActions(hideClipboardOverlay),
    ...createSpreadsheetStoreClipboardActions(),
  };
});
