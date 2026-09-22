import { CELL_TEXT_SIZE } from "./cell-text-layout";
import { FONT_FAMILY_OPTIONS } from "./font-family-options";
import {
  normalizeCellFontSize,
  type CellWrapStyle,
} from "./spreadsheet-ui-session";
import type { UiMessageKey } from "./ui-messages";

export const DEFAULT_FORMAT_FONT_SIZE = CELL_TEXT_SIZE;

export type UiTranslator = (
  key: UiMessageKey,
  values?: Record<string, string | number>,
) => string;

export interface FormatFontFamilyOption {
  label: string;
  value: string;
}

export function getFormatFontFamilyLabel(
  value: string | undefined,
  t: UiTranslator,
): string {
  if (!value) return t("toolbar.fontFamily.default");
  return FONT_FAMILY_OPTIONS.find((option) => option.value === value)?.label
    ?? t("toolbar.fontFamily.custom");
}

export function getFormatFontFamilyOptions(
  value: string | undefined,
  customLabel: string,
): readonly FormatFontFamilyOption[] {
  if (!value || FONT_FAMILY_OPTIONS.some((option) => option.value === value)) {
    return FONT_FAMILY_OPTIONS;
  }
  return [{ label: customLabel, value }, ...FONT_FAMILY_OPTIONS];
}

export function normalizeFormatFontSizeDraft(draft: string): number | undefined {
  return normalizeCellFontSize(Number.parseInt(draft, 10));
}

export function toFormatFontSizeValue(fontSize: number | undefined): number | undefined {
  const normalized = normalizeCellFontSize(fontSize);
  if (normalized === undefined) return undefined;
  return normalized === DEFAULT_FORMAT_FONT_SIZE ? undefined : normalized;
}

export function getTextWrapOptions(
  t: UiTranslator,
): Array<{ value: CellWrapStyle; label: string }> {
  return [
    { value: "overflow", label: t("toolbar.textWrapping.overflow") },
    { value: "wrap", label: t("toolbar.textWrapping.wrap") },
    { value: "clip", label: t("toolbar.textWrapping.clip") },
  ];
}
