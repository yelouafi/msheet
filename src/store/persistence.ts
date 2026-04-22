import type { NamedRange, Worksheet } from "../engine/core/types";
import type { SupportedFormulaLocale } from "../engine/formula/formula-locale";
import type { DateOrderPreference } from "../engine/temporal";

const STORAGE_KEY = "msheet-data";
const SAVE_DEBOUNCE_MS = 500;

export interface PersistedState {
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  namedRanges?: Record<string, NamedRange>;
  locale?: string;
  functionLanguage?: SupportedFormulaLocale;
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  thousandsSeparator?: string;
  currencySymbol?: string;
  customColors?: string[];
}

export function saveState(state: PersistedState): void {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
  } catch {
    // localStorage might be full or unavailable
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
      namedRanges: data.namedRanges ?? {},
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

export function debouncedSave(state: PersistedState): void {
  if (saveTimer) clearTimeout(saveTimer);
  saveTimer = setTimeout(() => saveState(state), SAVE_DEBOUNCE_MS);
}
