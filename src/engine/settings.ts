import type { SupportedFormulaLocale } from "./formula/formula-locale";
import { normalizeFunctionLanguageSetting } from "./formula/formula-locale";
import type { DateOrderPreference } from "./temporal";

export const DEFAULT_CURRENCY_SYMBOL = "$";

export function resolveDefaultSpreadsheetLocale(): string {
  return new Intl.DateTimeFormat().resolvedOptions().locale;
}

export interface SpreadsheetSettings {
  locale: string;
  functionLanguage: SupportedFormulaLocale;
  dateOrderPreference: DateOrderPreference;
  decimalSeparator: string;
  thousandsSeparator: string;
  currencySymbol: string;
}

export const DEFAULT_SPREADSHEET_SETTINGS: SpreadsheetSettings = {
  locale: resolveDefaultSpreadsheetLocale(),
  functionLanguage: normalizeFunctionLanguageSetting(undefined, resolveDefaultSpreadsheetLocale()),
  dateOrderPreference: "browser",
  decimalSeparator: "",
  thousandsSeparator: "",
  currencySymbol: DEFAULT_CURRENCY_SYMBOL,
};

export function normalizeSeparatorSetting(value: string | undefined): string {
  if (value === undefined) return "";
  return value.replace(/[\r\n]/g, "");
}

export function normalizeCurrencySetting(value: string | undefined): string {
  const normalized = (value ?? DEFAULT_CURRENCY_SYMBOL).replace(/[\r\n]/g, "");
  return normalized === "" ? DEFAULT_CURRENCY_SYMBOL : normalized;
}

export function normalizeLocaleSetting(value: string | undefined): string {
  const normalized = (value ?? resolveDefaultSpreadsheetLocale()).replace(/[\r\n]/g, "").trim();
  return normalized || resolveDefaultSpreadsheetLocale();
}

export function normalizeSpreadsheetSettings(
  settings?: Partial<SpreadsheetSettings>,
): SpreadsheetSettings {
  const locale = normalizeLocaleSetting(settings?.locale);
  return {
    locale,
    functionLanguage: normalizeFunctionLanguageSetting(settings?.functionLanguage, locale),
    dateOrderPreference: settings?.dateOrderPreference ?? DEFAULT_SPREADSHEET_SETTINGS.dateOrderPreference,
    decimalSeparator: normalizeSeparatorSetting(settings?.decimalSeparator),
    thousandsSeparator: normalizeSeparatorSetting(settings?.thousandsSeparator),
    currencySymbol: normalizeCurrencySetting(settings?.currencySymbol),
  };
}
