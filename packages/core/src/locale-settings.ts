export const DEFAULT_CURRENCY_SYMBOL = "$";
const DEFAULT_CURRENCY_BY_REGION: Record<string, string> = {
  FR: "EUR",
  US: "USD",
};

export function resolveDefaultSpreadsheetLocale(): string {
  return new Intl.DateTimeFormat().resolvedOptions().locale;
}

export function normalizeCurrencySetting(value: string | undefined): string {
  return (value ?? "").replace(/[\r\n]/g, "");
}

export function normalizeLocaleSetting(value: string | undefined): string {
  const normalized = (value ?? resolveDefaultSpreadsheetLocale()).replace(/[\r\n]/g, "").trim();
  return normalized || resolveDefaultSpreadsheetLocale();
}

export function resolveDefaultCurrencySymbol(locale?: string): string {
  const normalizedLocale = normalizeLocaleSetting(locale);
  const region = normalizedLocale.match(/[-_]([A-Za-z]{2})(?:[-_]|$)/)?.[1]?.toUpperCase();
  const currency = (region && DEFAULT_CURRENCY_BY_REGION[region]) ?? "USD";

  try {
    return new Intl.NumberFormat(normalizedLocale, {
      style: "currency",
      currency,
      currencyDisplay: "narrowSymbol",
    }).formatToParts(0).find((part) => part.type === "currency")?.value || DEFAULT_CURRENCY_SYMBOL;
  } catch {
    return DEFAULT_CURRENCY_SYMBOL;
  }
}

export function resolveCurrencySymbol(locale: string | undefined, value: string | undefined): string {
  const normalized = normalizeCurrencySetting(value);
  return normalized || resolveDefaultCurrencySymbol(locale);
}

