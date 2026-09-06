import { resolveDefaultSpreadsheetLocale, normalizeCurrencySetting, normalizeLocaleSetting } from "@msheet/core/locale-settings";
export { DEFAULT_CURRENCY_SYMBOL, resolveDefaultSpreadsheetLocale, normalizeCurrencySetting, normalizeLocaleSetting, resolveDefaultCurrencySymbol, resolveCurrencySymbol } from "@msheet/core/locale-settings";
import type { FormulaLanguageSetting } from "@msheet/formula/formula-locale";
import { normalizeFunctionLanguageSetting } from "@msheet/formula/formula-locale";
import type { DateOrderPreference } from "@msheet/core/temporal";

export interface SpreadsheetSettings {
  locale: string;
  functionLanguage: FormulaLanguageSetting;
  dateOrderPreference: DateOrderPreference;
  decimalSeparator: string;
  thousandsSeparator: string;
  currencySymbol: string;
}

export const DEFAULT_SPREADSHEET_SETTINGS: SpreadsheetSettings = {
  locale: resolveDefaultSpreadsheetLocale(),
  functionLanguage: normalizeFunctionLanguageSetting(undefined),
  dateOrderPreference: "browser",
  decimalSeparator: "",
  thousandsSeparator: "",
  currencySymbol: "",
};

export function normalizeSeparatorSetting(value: string | undefined): string {
  if (value === undefined) return "";
  return value.replace(/[\r\n]/g, "");
}

export function normalizeSpreadsheetSettings(
  settings?: Partial<SpreadsheetSettings>,
): SpreadsheetSettings {
  const locale = normalizeLocaleSetting(settings?.locale);
  return {
    locale,
    functionLanguage: normalizeFunctionLanguageSetting(settings?.functionLanguage),
    dateOrderPreference: settings?.dateOrderPreference ?? DEFAULT_SPREADSHEET_SETTINGS.dateOrderPreference,
    decimalSeparator: normalizeSeparatorSetting(settings?.decimalSeparator),
    thousandsSeparator: normalizeSeparatorSetting(settings?.thousandsSeparator),
    currencySymbol: normalizeCurrencySetting(settings?.currencySymbol),
  };
}
