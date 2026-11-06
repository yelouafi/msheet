import { ownData, type Immutable } from "../internal/owned-data";
import type { WorkbookSettings } from "../model/workbook";
import { normalizeDocumentColor, rememberDocumentCustomColor } from "@msheet/core/document-colors";

const fields = new Set<keyof WorkbookSettings>([
  "locale", "functionLanguage", "dateOrderPreference", "decimalSeparator",
  "thousandsSeparator", "currencySymbol", "workbookName",
]);

export const DEFAULT_WORKBOOK_SETTINGS: Immutable<WorkbookSettings> = ownData({
  locale: "en-US", functionLanguage: "", dateOrderPreference: "browser",
  decimalSeparator: "", thousandsSeparator: "", currencySymbol: "", workbookName: null,
});

/** Validated defaults for new/imported workbooks, independent of a document name. */
export function normalizeWorkbookRegionalSettings(patch: Omit<Partial<WorkbookSettings>, "workbookName">): Omit<WorkbookSettings, "workbookName"> {
  if (!patch || typeof patch !== "object" || Array.isArray(patch)) throw new TypeError("Regional settings must be a record.");
  if (Object.hasOwn(patch, "workbookName")) throw new TypeError("Regional settings cannot include workbookName.");
  const {workbookName: _name, ...regional} = prepareSettings(DEFAULT_WORKBOOK_SETTINGS, patch);
  return ownData(regional);
}

/** Settings-only operation. It cannot mutate cells or access publication. */
export function prepareSettings(current: Immutable<WorkbookSettings>, patch: Partial<WorkbookSettings>): Immutable<WorkbookSettings> {
  const input = ownData(patch);
  if (!input || typeof input !== "object" || Array.isArray(input)) throw new TypeError("Settings must be a record.");
  const next = { ...current };
  for (const [key, value] of Object.entries(input)) {
    if (!fields.has(key as keyof WorkbookSettings)) throw new TypeError(`Unknown workbook setting: ${key}`);
    if (value === undefined) continue;
    if (key === "workbookName") {
      if (value !== null && (typeof value !== "string" || !value.trim() || /[\r\n]/.test(value))) {
        throw new TypeError("Workbook name must be nonempty text or null.");
      }
      next.workbookName = value === null ? null : value.trim();
      continue;
    }
    if (typeof value !== "string" || /[\r\n]/.test(value)) throw new TypeError(`Invalid workbook setting: ${key}`);
    switch (key) {
      case "locale":
        try {next.locale = Intl.getCanonicalLocales(value.trim())[0] ?? "en-US";}
        catch {throw new TypeError("Invalid workbook locale.");}
        break;
      case "functionLanguage":
        if (value !== "" && value !== "en" && value !== "fr") throw new TypeError("Unsupported formula language.");
        next.functionLanguage = value;
        break;
      case "dateOrderPreference":
        if (value !== "browser" && value !== "mdy" && value !== "dmy" && value !== "ymd") throw new TypeError("Invalid date order.");
        next.dateOrderPreference = value;
        break;
      case "decimalSeparator":
        if (value !== "" && ([...value].length !== 1 || /[\d+\-%()/:eE\s]/u.test(value))) throw new TypeError("Invalid decimal separator.");
        next.decimalSeparator = value;
        break;
      case "thousandsSeparator":
        if (value !== "" && ([...value].length !== 1 || /[\d+\-eE]/u.test(value))) throw new TypeError("Invalid thousands separator.");
        next.thousandsSeparator = value;
        break;
      case "currencySymbol": next.currencySymbol = value; break;
    }
  }
  if (next.decimalSeparator && next.thousandsSeparator && next.decimalSeparator === next.thousandsSeparator) throw new TypeError("Numeric separators must differ.");
  return [...fields].every(field => next[field] === current[field]) ? current : ownData(next);
}

export function prepareCustomColor(current: readonly string[], color: string): readonly string[] {
  if (!normalizeDocumentColor(color)) throw new TypeError("Invalid custom color.");
  const next = rememberDocumentCustomColor(current, color);
  return next.length === current.length && next.every((value, index) => value === current[index])
    ? current : ownData(next);
}
