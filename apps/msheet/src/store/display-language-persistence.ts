import type { DisplayLanguageSetting } from "../ui/display-language";
import { normalizeDisplayLanguageSetting } from "../ui/display-language";

export const UI_SETTINGS_STORAGE_KEY = "msheet-ui-settings";

export type WorksheetViewMode = "normal" | "page-layout" | "page-break-preview";

export interface PersistedUiSettings {
  displayLanguage?: DisplayLanguageSetting;
  showFormulaBar?: boolean;
  showFormulas?: boolean;
  showHeadings?: boolean;
  worksheetViewMode?: WorksheetViewMode;
}

function normalizeWorksheetViewMode(value: unknown): WorksheetViewMode | undefined {
  return value === "normal" || value === "page-layout" || value === "page-break-preview"
    ? value
    : undefined;
}

export function loadPersistedUiSettings(): PersistedUiSettings {
  try {
    if (typeof localStorage === "undefined") return {};
    const raw = localStorage.getItem(UI_SETTINGS_STORAGE_KEY);
    if (!raw) return {};
    const data = JSON.parse(raw) as PersistedUiSettings;
    if (!data || typeof data !== "object" || Array.isArray(data)) return {};
    const worksheetViewMode = normalizeWorksheetViewMode(data.worksheetViewMode);
    return {
      ...(typeof data.displayLanguage === "string"
        ? { displayLanguage: normalizeDisplayLanguageSetting(data.displayLanguage) }
        : {}),
      ...(typeof data.showFormulaBar === "boolean"
        ? { showFormulaBar: data.showFormulaBar }
        : {}),
      ...(typeof data.showFormulas === "boolean"
        ? { showFormulas: data.showFormulas }
        : {}),
      ...(typeof data.showHeadings === "boolean"
        ? { showHeadings: data.showHeadings }
        : {}),
      ...(worksheetViewMode
        ? { worksheetViewMode }
        : {}),
    };
  } catch {
    return {};
  }
}

export function savePersistedUiSettings(settings: PersistedUiSettings): void {
  try {
    if (typeof localStorage === "undefined") return;
    const worksheetViewMode = normalizeWorksheetViewMode(settings.worksheetViewMode);
    const normalized: PersistedUiSettings = {
      ...(typeof settings.displayLanguage === "string"
        ? { displayLanguage: normalizeDisplayLanguageSetting(settings.displayLanguage) }
        : {}),
      ...(typeof settings.showFormulaBar === "boolean"
        ? { showFormulaBar: settings.showFormulaBar }
        : {}),
      ...(typeof settings.showFormulas === "boolean"
        ? { showFormulas: settings.showFormulas }
        : {}),
      ...(typeof settings.showHeadings === "boolean"
        ? { showHeadings: settings.showHeadings }
        : {}),
      ...(worksheetViewMode
        ? { worksheetViewMode }
        : {}),
    };
    localStorage.setItem(
      UI_SETTINGS_STORAGE_KEY,
      JSON.stringify(normalized),
    );
  } catch {
    // localStorage might be full or unavailable
  }
}

export function updatePersistedUiSettings(patch: PersistedUiSettings): void {
  savePersistedUiSettings({
    ...loadPersistedUiSettings(),
    ...patch,
  });
}

export function loadPersistedDisplayLanguage(): DisplayLanguageSetting {
  return loadPersistedUiSettings().displayLanguage ?? "";
}

export function savePersistedDisplayLanguage(displayLanguage: DisplayLanguageSetting): void {
  updatePersistedUiSettings({ displayLanguage: normalizeDisplayLanguageSetting(displayLanguage) });
}

export function loadPersistedShowFormulaBar(): boolean {
  return loadPersistedUiSettings().showFormulaBar ?? true;
}

export function savePersistedShowFormulaBar(showFormulaBar: boolean): void {
  updatePersistedUiSettings({ showFormulaBar });
}

export function loadPersistedShowFormulas(): boolean {
  return loadPersistedUiSettings().showFormulas ?? false;
}

export function savePersistedShowFormulas(showFormulas: boolean): void {
  updatePersistedUiSettings({ showFormulas });
}

export function loadPersistedShowHeadings(): boolean {
  return loadPersistedUiSettings().showHeadings ?? true;
}

export function savePersistedShowHeadings(showHeadings: boolean): void {
  updatePersistedUiSettings({ showHeadings });
}

export function loadPersistedWorksheetViewMode(): WorksheetViewMode {
  return loadPersistedUiSettings().worksheetViewMode ?? "normal";
}

export function savePersistedWorksheetViewMode(worksheetViewMode: WorksheetViewMode): void {
  updatePersistedUiSettings({ worksheetViewMode });
}
