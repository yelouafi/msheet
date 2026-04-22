export type SupportedFormulaLocale = "en" | "fr";

export function resolveSupportedFormulaLocale(
  locale?: string,
): SupportedFormulaLocale {
  return locale?.toLowerCase().startsWith("fr") ? "fr" : "en";
}
