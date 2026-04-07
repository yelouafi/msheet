import type { Worksheet } from "../engine/core/types";

const STORAGE_KEY = "msheet-data";
const SAVE_DEBOUNCE_MS = 500;

export interface PersistedState {
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  activeSheetId: string;
}

export function saveState(state: PersistedState): void {
  try {
    // Strip formula ASTs before serializing (they'll be re-parsed on load)
    const cleaned: PersistedState = {
      ...state,
      sheets: {},
    };
    for (const [id, sheet] of Object.entries(state.sheets)) {
      const cells: Record<string, { input: string; format?: typeof sheet.cells[string]["format"] }> = {};
      for (const [key, cell] of Object.entries(sheet.cells)) {
        cells[key] = { input: cell.input, format: cell.format };
      }
      cleaned.sheets[id] = {
        ...sheet,
        cells: cells as typeof sheet.cells,
      };
    }
    localStorage.setItem(STORAGE_KEY, JSON.stringify(cleaned));
  } catch {
    // localStorage might be full or unavailable
  }
}

export function loadState(): PersistedState | null {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return null;
    const data = JSON.parse(raw) as PersistedState;
    if (!data.sheets || !data.sheetOrder || !data.activeSheetId) return null;
    return data;
  } catch {
    return null;
  }
}

let saveTimer: ReturnType<typeof setTimeout> | null = null;

export function debouncedSave(state: PersistedState): void {
  if (saveTimer) clearTimeout(saveTimer);
  saveTimer = setTimeout(() => saveState(state), SAVE_DEBOUNCE_MS);
}
