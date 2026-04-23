export type SupportedFormulaLocale = "en" | "fr";
export type FormulaLanguageSetting = SupportedFormulaLocale | "";

export function resolveSupportedFormulaLocale(
  locale?: string,
): SupportedFormulaLocale {
  return locale?.toLowerCase().startsWith("fr") ? "fr" : "en";
}

export function normalizeFunctionLanguageSetting(
  value?: string,
): FormulaLanguageSetting {
  if (value === undefined || value === null) return "";
  const normalized = value.replace(/[\r\n]/g, "").trim().toLowerCase();
  if (normalized === "") return "";
  return normalized.startsWith("fr") ? "fr" : "en";
}

export function resolveFormulaLocale(
  options: {
    locale?: string;
    functionLanguage?: string;
  } = {},
): SupportedFormulaLocale {
  const functionLanguage = normalizeFunctionLanguageSetting(options.functionLanguage);
  return functionLanguage || resolveSupportedFormulaLocale(options.locale);
}
