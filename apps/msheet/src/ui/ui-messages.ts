import {
  resolveDisplayLanguage,
  type DisplayLanguageSetting,
  type SupportedDisplayLanguage,
} from "./display-language";
import type { UiMessageKey, UiMessageValues } from "./ui-i18n/contract";
import { EN_UI_MESSAGES } from "./ui-i18n/en";
import { FR_UI_MESSAGES } from "./ui-i18n/fr";

export type { UiMessageKey } from "./ui-i18n/contract";

const UI_MESSAGES: Record<SupportedDisplayLanguage, Record<UiMessageKey, string>> = {
  en: EN_UI_MESSAGES,
  fr: FR_UI_MESSAGES,
};

export function getUiMessage(
  language: SupportedDisplayLanguage,
  key: UiMessageKey,
  values: UiMessageValues = {},
): string {
  const template = UI_MESSAGES[language][key];
  return template.replace(/\{\{(\w+)\}\}/g, (_match, name: string) => String(values[name] ?? ""));
}

/** Explicit app-chrome language; independent of either workbook runtime. */
export function getUiStrings(displayLanguage: DisplayLanguageSetting = "") {
  const language = resolveDisplayLanguage({displayLanguage});
  return {displayLanguage, language, t: (key: UiMessageKey, values?: UiMessageValues) => getUiMessage(language, key, values)};
}

export function getResolvedUiLanguageName(
  uiLanguage: SupportedDisplayLanguage,
  targetLanguage: SupportedDisplayLanguage,
): string {
  return getUiMessage(uiLanguage, targetLanguage === "fr" ? "language.french" : "language.english");
}

export function getResolvedUiLanguageLabel(
  uiLanguage: SupportedDisplayLanguage,
  displayLanguage: DisplayLanguageSetting,
): string {
  const resolvedLanguage = resolveDisplayLanguage({ displayLanguage });
  if (displayLanguage === "") {
    return getUiMessage(uiLanguage, "common.autoCurrent", {
      value: getResolvedUiLanguageName(uiLanguage, resolvedLanguage),
    });
  }
  return getResolvedUiLanguageName(uiLanguage, resolvedLanguage);
}
