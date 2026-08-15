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
import {
  getShowFormulaBar,
  resetShowFormulaBar,
  subscribeShowFormulaBar,
} from "../ui/formula-bar-visibility-model";
import {
  getShowHeadings,
  resetShowHeadings,
  subscribeShowHeadings,
} from "../ui/worksheet-headings-visibility-model";
import {
  getShowFormulas,
  resetShowFormulas,
  subscribeShowFormulas,
} from "../ui/show-formulas-model";
import { reloadWorkbookIdentity } from "../workbook-identity";
import {
  getWorksheetViewMode,
  resetWorksheetViewMode,
  subscribeWorksheetViewMode,
} from "../ui/worksheet-view-mode-model";
import {
  clearSplitPanePreferences,
  resetSplitPanePreferences,
} from "../ui/split-pane-preferences-model";

let syncStoreState: ((partial: Partial<SpreadsheetStore>) => void) | null = null;
let detachStoreDisplayLanguageListener = () => {};
let detachStoreShowFormulaBarListener = () => {};
let detachStoreShowHeadingsListener = () => {};
let detachStoreShowFormulasListener = () => {};
let detachStoreWorksheetViewModeListener = () => {};

function composeStoreState(): SpreadsheetStoreSnapshot {
  return {
    runtimeId: getSpreadsheetRuntime().id,
    displayLanguage: getDisplayLanguage(),
    showFormulaBar: getShowFormulaBar(),
    showFormulas: getShowFormulas(),
    showHeadings: getShowHeadings(),
    worksheetViewMode: getWorksheetViewMode(),
  };
}

function attachStoreDisplayLanguageListener(set: (partial: Partial<SpreadsheetStore>) => void) {
  detachStoreDisplayLanguageListener();
  detachStoreDisplayLanguageListener = subscribeDisplayLanguage((displayLanguage) => {
    set({ displayLanguage });
  });
  detachStoreShowFormulaBarListener();
  detachStoreShowFormulaBarListener = subscribeShowFormulaBar((showFormulaBar) => {
    set({ showFormulaBar });
  });
  detachStoreShowHeadingsListener();
  detachStoreShowHeadingsListener = subscribeShowHeadings((showHeadings) => {
    set({ showHeadings });
  });
  detachStoreShowFormulasListener();
  detachStoreShowFormulasListener = subscribeShowFormulas((showFormulas) => {
    set({ showFormulas });
  });
  detachStoreWorksheetViewModeListener();
  detachStoreWorksheetViewModeListener = subscribeWorksheetViewMode((worksheetViewMode) => {
    set({ worksheetViewMode });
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
  resetShowFormulaBar(options.showFormulaBar);
  resetShowHeadings(options.showHeadings);
  resetShowFormulas(options.showFormulas);
  resetWorksheetViewMode(options.worksheetViewMode);
  resetSplitPanePreferences();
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
  resetShowFormulaBar(options.showFormulaBar);
  resetShowHeadings(options.showHeadings);
  resetShowFormulas(options.showFormulas);
  resetWorksheetViewMode(options.worksheetViewMode);
  resetSplitPanePreferences();
  await initializeSpreadsheetRuntime({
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
}

export function replaceSpreadsheetStoreDocument(state: PersistedState): void {
  clearSplitPanePreferences();
  replaceSpreadsheetRuntimeDocument(state);
  syncStoreFromRuntime();
}

export function createNewSpreadsheetStoreDocument(): void {
  clearSplitPanePreferences();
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
