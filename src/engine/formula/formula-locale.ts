export type SupportedFormulaLocale = "en" | "fr";

export function resolveSupportedFormulaLocale(
  locale?: string,
): SupportedFormulaLocale {
  return locale?.toLowerCase().startsWith("fr") ? "fr" : "en";
}

export function normalizeFunctionLanguageSetting(
  value?: string,
  spreadsheetLocale?: string,
): SupportedFormulaLocale {
  if (value !== undefined) {
    return resolveSupportedFormulaLocale(value);
  }
  return resolveSupportedFormulaLocale(spreadsheetLocale);
}

export function resolveFormulaLocale(
  options: {
    locale?: string;
    functionLanguage?: string;
  } = {},
): SupportedFormulaLocale {
  return normalizeFunctionLanguageSetting(options.functionLanguage, options.locale);
}
