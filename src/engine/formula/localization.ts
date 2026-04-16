import type { SupportedFormulaLocale } from "./function-definition";

const TRUE_LITERALS = new Set(["TRUE", "VRAI"]);
const FALSE_LITERALS = new Set(["FALSE", "FAUX"]);

export function resolveBooleanLiteral(text: string): boolean | null {
  const upper = text.trim().toUpperCase();
  if (TRUE_LITERALS.has(upper)) return true;
  if (FALSE_LITERALS.has(upper)) return false;
  return null;
}

export function getLocalizedBooleanLiteral(
  value: boolean,
  locale: SupportedFormulaLocale = "en",
): string {
  if (locale === "fr") {
    return value ? "VRAI" : "FAUX";
  }
  return value ? "TRUE" : "FALSE";
}

export function getCanonicalBooleanLiteral(value: boolean): string {
  return getLocalizedBooleanLiteral(value, "en");
}
