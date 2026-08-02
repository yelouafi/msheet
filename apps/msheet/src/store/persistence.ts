import type { PersistedState } from "@msheet/workbook";
import {
  publishUiFeedback,
  setWorkbookSaveState,
} from "../ui-feedback";

const STORAGE_KEY = "msheet-data";
const SAVE_DEBOUNCE_MS = 500;

function saveState(state: PersistedState): void {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    setWorkbookSaveState("saved");
  } catch {
    setWorkbookSaveState("error");
    publishUiFeedback({ code: "saveFailed" });
  }
}

export function loadState(): PersistedState | null {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return null;
    const data = JSON.parse(raw) as PersistedState & { activeSheetId?: string };
    if (!data.sheets || !data.sheetOrder) return null;
    return {
      sheets: data.sheets,
      sheetOrder: data.sheetOrder,
      config: data.config,
      namedRanges: data.namedRanges ?? {},
      tables: data.tables ?? {},
      pivotSources: data.pivotSources ?? {},
      pivotTables: data.pivotTables ?? {},
      sheetObjects: data.sheetObjects ?? {},
      locale: data.locale,
      functionLanguage: data.functionLanguage,
      dateOrderPreference: data.dateOrderPreference,
      decimalSeparator: data.decimalSeparator,
      thousandsSeparator: data.thousandsSeparator,
      currencySymbol: data.currencySymbol,
      customColors: data.customColors,
    };
  } catch {
    return null;
  }
}

let saveTimer: ReturnType<typeof setTimeout> | null = null;

export function replaceRecoveryState(state: PersistedState): void {
  if (saveTimer) {
    clearTimeout(saveTimer);
    saveTimer = null;
  }
  saveState(state);
}

export function debouncedSave(state: PersistedState): void {
  if (saveTimer) clearTimeout(saveTimer);
  setWorkbookSaveState("saving");
  saveTimer = setTimeout(() => saveState(state), SAVE_DEBOUNCE_MS);
}
