import type { DateOrderPreference } from "./temporal";

export const DEFAULT_CURRENCY_SYMBOL = "$";

export interface SpreadsheetSettings {
  dateOrderPreference: DateOrderPreference;
  decimalSeparator: string;
  thousandsSeparator: string;
  currencySymbol: string;
}

export const DEFAULT_SPREADSHEET_SETTINGS: SpreadsheetSettings = {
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

export function normalizeSpreadsheetSettings(
  settings?: Partial<SpreadsheetSettings>,
): SpreadsheetSettings {
  return {
    dateOrderPreference: settings?.dateOrderPreference ?? DEFAULT_SPREADSHEET_SETTINGS.dateOrderPreference,
    decimalSeparator: normalizeSeparatorSetting(settings?.decimalSeparator),
    thousandsSeparator: normalizeSeparatorSetting(settings?.thousandsSeparator),
    currencySymbol: normalizeCurrencySetting(settings?.currencySymbol),
  };
}
