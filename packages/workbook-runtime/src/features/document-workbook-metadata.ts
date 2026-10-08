import { MAX_DOCUMENT_CUSTOM_COLORS, normalizeDocumentColor } from "@msheet/core/document-colors";
import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord } from "../model/document-record";
import type { WorkbookSettings } from "../model/workbook";
import { prepareSettings } from "./settings";

const settingFields = {
  locale: true, functionLanguage: true, dateOrderPreference: true, decimalSeparator: true,
  thousandsSeparator: true, currencySymbol: true, workbookName: true,
} satisfies Record<keyof WorkbookSettings, true>;

/** Decode complete persisted settings; absent fields are not interpreted as a
 * command patch. Locale and qualifier validation is shared with authoring. */
export function decodeDocumentWorkbookMetadata(settingsInput: unknown, gridInput: unknown, colorsInput: unknown, budget: CalculationBudget) {
  const settings = readDocumentRecord(settingsInput, Object.keys(settingFields));
  for (const key of Object.keys(settingFields)) {
    if (key === "workbookName" ? settings[key] !== null && typeof settings[key] !== "string" : typeof settings[key] !== "string") throw new TypeError("Missing or invalid workbook setting.");
  }
  // All fields are descriptor-captured primitives before the command participant
  // performs semantic validation; no unknown object graph is copied by it.
  const captured = settings as unknown as WorkbookSettings;
  const normalized = prepareSettings(captured, captured);
  const grid = readDocumentRecord(gridInput, ["rows", "cols"]);
  if (typeof grid.rows !== "number" || !Number.isSafeInteger(grid.rows) || grid.rows < 1
    || typeof grid.cols !== "number" || !Number.isSafeInteger(grid.cols) || grid.cols < 1) throw new TypeError("Invalid default workbook grid.");
  if (!Array.isArray(colorsInput) || colorsInput.length > MAX_DOCUMENT_CUSTOM_COLORS) throw new TypeError("Invalid workbook custom-color collection.");
  budget.charge("maxMaterializedCells", colorsInput.length);
  const customColors: string[] = [], seen = new Set<string>();
  for (let index = 0; index < colorsInput.length; index++) {
    const field = Object.getOwnPropertyDescriptor(colorsInput, String(index));
    if (!field || !("value" in field) || typeof field.value !== "string") throw new TypeError("Invalid workbook custom-color entry.");
    const color = normalizeDocumentColor(field.value);
    if (!color || seen.has(color)) throw new TypeError("Invalid or duplicate workbook custom color.");
    seen.add(color); customColors.push(color);
  }
  return ownData({settings: normalized, defaultGrid: {rows: grid.rows, cols: grid.cols}, customColors});
}
