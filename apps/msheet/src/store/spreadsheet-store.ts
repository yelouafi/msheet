import { create } from "zustand";
import {
  getSpreadsheetRuntime,
  createNewSpreadsheetRuntimeDocument,
  initializeSpreadsheetRuntime,
  replaceSpreadsheetRuntimeDocument,
  resetSpreadsheetRuntime,
} from "./spreadsheet-runtime";
import type { PersistedState } from "./spreadsheet-runtime";
import type {
  SpreadsheetStore,
  SpreadsheetStoreRuntimeOptions,
  SpreadsheetStoreSnapshot,
} from "./spreadsheet-store-types";
import {
  getDisplayLanguage,
  resetDisplayLanguage,
  subscribeDisplayLanguage,
} from "./display-language-model";
import { reloadWorkbookIdentity } from "../workbook-identity";

let syncStoreState: ((partial: Partial<SpreadsheetStore>) => void) | null = null;
let detachStoreDisplayLanguageListener = () => {};

function composeStoreState(): SpreadsheetStoreSnapshot {
  return {
    runtimeId: getSpreadsheetRuntime().id,
    displayLanguage: getDisplayLanguage(),
  };
}

function attachStoreDisplayLanguageListener(set: (partial: Partial<SpreadsheetStore>) => void) {
  detachStoreDisplayLanguageListener();
  detachStoreDisplayLanguageListener = subscribeDisplayLanguage((displayLanguage) => {
    set({ displayLanguage });
  });
}

function syncStoreFromRuntime(): void {
  if (!syncStoreState) return;
  useSpreadsheetStore.setState({
    ...composeStoreState(),
  });
}

export function resetSpreadsheetStore(options: SpreadsheetStoreRuntimeOptions = {}): void {
  reloadWorkbookIdentity();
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
  reloadWorkbookIdentity();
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

export function replaceSpreadsheetStoreDocument(state: PersistedState): void {
  replaceSpreadsheetRuntimeDocument(state);
  syncStoreFromRuntime();
}

export function createNewSpreadsheetStoreDocument(): void {
  createNewSpreadsheetRuntimeDocument();
  syncStoreFromRuntime();
}

// ---------------------------------------------------------------------------
// Zustand store — React host snapshot for runtime replacement and UI settings
// ---------------------------------------------------------------------------
export const useSpreadsheetStore = create<SpreadsheetStore>((set, _get) => {
  syncStoreState = set;
  attachStoreDisplayLanguageListener(set);

  return {
    ...composeStoreState(),
  };
});
