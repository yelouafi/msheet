import type { DisplayLanguageSetting } from "../ui/display-language";
import { normalizeDisplayLanguageSetting } from "../ui/display-language";

export const UI_SETTINGS_STORAGE_KEY = "msheet-ui-settings";

export interface PersistedUiSettings {
  displayLanguage?: DisplayLanguageSetting;
  showFormulaBar?: boolean;
  showFormulas?: boolean;
  showHeadings?: boolean;
}

export function loadPersistedUiSettings(): PersistedUiSettings {
  try {
    if (typeof localStorage === "undefined") return {};
    const raw = localStorage.getItem(UI_SETTINGS_STORAGE_KEY);
    if (!raw) return {};
    const data = JSON.parse(raw) as PersistedUiSettings;
    if (!data || typeof data !== "object" || Array.isArray(data)) return {};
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
    };
  } catch {
    return {};
  }
}

export function savePersistedUiSettings(settings: PersistedUiSettings): void {
  try {
    if (typeof localStorage === "undefined") return;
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
