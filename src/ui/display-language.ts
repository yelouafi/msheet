export type SupportedDisplayLanguage = "en" | "fr";
export type DisplayLanguageSetting = SupportedDisplayLanguage | "";

export function resolveDefaultDisplayLanguageLocale(): string {
  if (typeof navigator !== "undefined") {
    const preferredLanguage = navigator.languages?.[0] ?? navigator.language;
    if (preferredLanguage) {
      return preferredLanguage;
    }
  }
  return new Intl.DateTimeFormat().resolvedOptions().locale;
}

export function resolveSupportedDisplayLanguage(locale?: string): SupportedDisplayLanguage {
  const normalized = (locale ?? resolveDefaultDisplayLanguageLocale()).toLowerCase();
  if (normalized.startsWith("fr")) {
    return "fr";
  }
  return "en";
}

export function normalizeDisplayLanguageSetting(value: string | undefined): DisplayLanguageSetting {
  if (value === "en" || value === "fr") {
    return value;
  }
  return "";
}

export function resolveDisplayLanguage(options: {
  displayLanguage?: DisplayLanguageSetting;
  browserLanguage?: string;
} = {}): SupportedDisplayLanguage {
  return options.displayLanguage || resolveSupportedDisplayLanguage(options.browserLanguage);
}
