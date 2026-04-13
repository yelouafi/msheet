import type { DateOrderPreference } from "./temporal";

export interface SpreadsheetSettings {
  dateOrderPreference: DateOrderPreference;
  decimalSeparator: string;
  thousandsSeparator: string;
}

export const DEFAULT_SPREADSHEET_SETTINGS: SpreadsheetSettings = {
  dateOrderPreference: "browser",
  decimalSeparator: "",
  thousandsSeparator: "",
};

export function normalizeSeparatorSetting(value: string | undefined): string {
  if (value === undefined) return "";
  return value.replace(/[\r\n]/g, "");
}

export function normalizeSpreadsheetSettings(
  settings?: Partial<SpreadsheetSettings>,
): SpreadsheetSettings {
  return {
    dateOrderPreference: settings?.dateOrderPreference ?? DEFAULT_SPREADSHEET_SETTINGS.dateOrderPreference,
    decimalSeparator: normalizeSeparatorSetting(settings?.decimalSeparator),
    thousandsSeparator: normalizeSeparatorSetting(settings?.thousandsSeparator),
  };
}
