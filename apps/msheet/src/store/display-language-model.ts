import type { DisplayLanguageSetting } from "../ui/display-language";
import { normalizeDisplayLanguageSetting } from "../ui/display-language";
import {
  loadPersistedDisplayLanguage,
  savePersistedDisplayLanguage,
} from "./display-language-persistence";
import { session } from "./spreadsheet-runtime";

type DisplayLanguageListener = (displayLanguage: DisplayLanguageSetting) => void;

let displayLanguageSetting = loadPersistedDisplayLanguage();
const listeners = new Set<DisplayLanguageListener>();

function notifyDisplayLanguageListeners(): void {
  for (const listener of listeners) {
    listener(displayLanguageSetting);
  }
}

export function getDisplayLanguage(): DisplayLanguageSetting {
  return displayLanguageSetting;
}

export function resetDisplayLanguage(
  displayLanguage?: DisplayLanguageSetting,
): DisplayLanguageSetting {
  displayLanguageSetting = displayLanguage === undefined
    ? loadPersistedDisplayLanguage()
    : normalizeDisplayLanguageSetting(displayLanguage);
  notifyDisplayLanguageListeners();
  return displayLanguageSetting;
}

export function setDisplayLanguage(displayLanguage: DisplayLanguageSetting): void {
  displayLanguageSetting = normalizeDisplayLanguageSetting(displayLanguage);
  savePersistedDisplayLanguage(displayLanguageSetting);
  notifyDisplayLanguageListeners();
  session.clipboard.dismissOverlay();
}

export function subscribeDisplayLanguage(
  listener: DisplayLanguageListener,
): () => void {
  listeners.add(listener);
  return () => {
    listeners.delete(listener);
  };
}
