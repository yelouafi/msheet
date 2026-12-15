import {ownData} from "@msheet/core/owned-data";
import {CELL_HORIZONTAL_ALIGNS, CELL_VERTICAL_ALIGNS, CELL_WRAP_STYLES, DEFAULT_CELL_FONT_SIZE, MAX_CELL_FONT_SIZE,
  MIN_CELL_FONT_SIZE, normalizeCellFontSize} from "@msheet/core/cell-format";
import {resolveNumericSeparators, type NumericSeparatorSettings} from "@msheet/core/numeric";
import {resolveCurrencySymbol} from "@msheet/core/locale-settings";
import type {SpreadsheetSettings} from "./display-format-menu";

/**
 * Format option lists and font-size rules that do not depend on a selection, so every surface that edits a cell
 * format (toolbar, conditional-format editor) offers the same choices and validates typed sizes the same way.
 */
export function getWorkbookFormatOptionsReadModel(settings: NumericSeparatorSettings = {}) {
  return ownData({
    fontSize: {min: MIN_CELL_FONT_SIZE, max: MAX_CELL_FONT_SIZE, default: DEFAULT_CELL_FONT_SIZE,
      decimalSeparator: resolveNumericSeparators(settings).decimalSeparator},
    wrapStyles: [...CELL_WRAP_STYLES],
    horizontalAligns: [...CELL_HORIZONTAL_ALIGNS],
    verticalAligns: [...CELL_VERTICAL_ALIGNS],
  });
}

/** The size one step away from `size` (the default size when unset), kept within the font-size bounds. */
export function stepWorkbookFontSize(size: number | undefined, delta: -1 | 1): number {
  return Math.max(MIN_CELL_FONT_SIZE, Math.min(MAX_CELL_FONT_SIZE, (size ?? DEFAULT_CELL_FONT_SIZE) + delta));
}

/** The decrease and increase steps from `size`; a step is disabled at its bound or when the surface is disabled. */
export function getWorkbookFontSizeSteps(size: number | undefined, enabled = true) {
  const current = size ?? DEFAULT_CELL_FONT_SIZE;
  return ([-1, 1] as const).map(delta => ({delta, fontSize: stepWorkbookFontSize(size, delta),
    enabled: enabled && (delta < 0 ? current > MIN_CELL_FONT_SIZE : current < MAX_CELL_FONT_SIZE)}));
}

export type WorkbookFontSizeDraft = {status: "valid"; fontSize: number} | {status: "reset"} | {status: "invalid"};

const escapeRegExp = (text: string) => text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

/**
 * Interprets a typed font size. Empty text resets the size to the default; digits with an optional fraction in the
 * workbook's decimal separator are a size, rounded and kept within the bounds; zero, negative and other text is
 * invalid and changes nothing.
 */
export function parseWorkbookFontSizeDraft(draft: string, decimalSeparator: string): WorkbookFontSizeDraft {
  const text = draft.trim();
  if (text === "") return {status: "reset"};
  const match = new RegExp(`^(\\d*)(?:${escapeRegExp(decimalSeparator)}(\\d+))?$`).exec(text);
  if (!match || (match[1] === "" && match[2] === undefined)) return {status: "invalid"};
  const value = Number(`${match[1] || "0"}.${match[2] ?? "0"}`);
  const fontSize = value > 0 ? normalizeCellFontSize(value) : undefined;
  return fontSize === undefined ? {status: "invalid"} : {status: "valid", fontSize};
}

/** What a number format picker needs to label and preview formats in the workbook's locale. */
export function getWorkbookNumberFormatSettings(settings: SpreadsheetSettings) {
  return {locale: settings.locale, functionLanguage: settings.functionLanguage, dateOrderPreference: settings.dateOrderPreference,
    currencySymbol: resolveCurrencySymbol(settings.locale, settings.currencySymbol), ...resolveNumericSeparators(settings)};
}
