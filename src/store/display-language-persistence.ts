import type { DisplayLanguageSetting } from "../ui/display-language";
import { normalizeDisplayLanguageSetting } from "../ui/display-language";

const UI_SETTINGS_STORAGE_KEY = "msheet-ui-settings";

interface PersistedUiSettings {
  displayLanguage?: DisplayLanguageSetting;
}

export function loadPersistedDisplayLanguage(): DisplayLanguageSetting {
  try {
    const raw = localStorage.getItem(UI_SETTINGS_STORAGE_KEY);
    if (!raw) return "";
    const data = JSON.parse(raw) as PersistedUiSettings;
    return normalizeDisplayLanguageSetting(data.displayLanguage);
  } catch {
    return "";
  }
}

export function savePersistedDisplayLanguage(displayLanguage: DisplayLanguageSetting): void {
  try {
    localStorage.setItem(
      UI_SETTINGS_STORAGE_KEY,
      JSON.stringify({ displayLanguage: normalizeDisplayLanguageSetting(displayLanguage) }),
    );
  } catch {
    // localStorage might be full or unavailable
  }
}
