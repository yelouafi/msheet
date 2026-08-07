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

function reportSaveFailure(): void {
  setWorkbookSaveState("error");
  publishUiFeedback({ code: "saveFailed" });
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
let pendingStateFactory: (() => PersistedState) | null = null;

export function replaceRecoveryState(state: PersistedState): void {
  if (saveTimer) {
    clearTimeout(saveTimer);
    saveTimer = null;
  }
  pendingStateFactory = null;
  saveState(state);
}

export function debouncedSave(state: PersistedState): void {
  scheduleDebouncedSave(() => state);
}

export function scheduleDebouncedSave(
  createState: () => PersistedState,
): void {
  if (saveTimer) clearTimeout(saveTimer);
  pendingStateFactory = createState;
  setWorkbookSaveState("saving");
  saveTimer = setTimeout(() => {
    saveTimer = null;
    const factory = pendingStateFactory;
    pendingStateFactory = null;
    if (!factory) return;
    try {
      saveState(factory());
    } catch {
      reportSaveFailure();
    }
  }, SAVE_DEBOUNCE_MS);
}
