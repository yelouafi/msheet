import type { CellFormat, Worksheet } from "./core/types";

export const DEFAULT_CELL_FONT_SIZE = 13;
export const MIN_CELL_FONT_SIZE = 6;
export const MAX_CELL_FONT_SIZE = 72;

function setFormatValue<K extends keyof CellFormat>(
  target: CellFormat,
  key: K,
  value: CellFormat[K] | undefined,
): void {
  if (value !== undefined) {
    target[key] = value;
  }
}

function normalizeDisplayFormat(format: Partial<CellFormat>): string | undefined {
  const trimmed = format.displayFormat?.trim();
  return trimmed ? trimmed : undefined;
}

function normalizeFontFamily(format: Partial<CellFormat>): string | undefined {
  const trimmed = format.fontFamily?.trim();
  return trimmed ? trimmed : undefined;
}

export function normalizeCellFontSize(fontSize: number | undefined): number | undefined {
  if (fontSize === undefined || !Number.isFinite(fontSize)) return undefined;
  return Math.min(MAX_CELL_FONT_SIZE, Math.max(MIN_CELL_FONT_SIZE, Math.round(fontSize)));
}

export function normalizeCellFormat(
  format?: Partial<CellFormat>,
): CellFormat | undefined {
  if (!format) return undefined;

  const normalized: CellFormat = {};
  setFormatValue(normalized, "bold", format.bold);
  setFormatValue(normalized, "italic", format.italic);
  setFormatValue(normalized, "underline", format.underline);
  setFormatValue(normalized, "strikethrough", format.strikethrough);
  setFormatValue(normalized, "fontFamily", normalizeFontFamily(format));
  setFormatValue(normalized, "fontSize", normalizeCellFontSize(format.fontSize));
  setFormatValue(normalized, "textColor", format.textColor);
  setFormatValue(normalized, "bgColor", format.bgColor);
  setFormatValue(normalized, "align", format.align);
  setFormatValue(normalized, "verticalAlign", format.verticalAlign);
  setFormatValue(normalized, "wrapStyle", format.wrapStyle);
  setFormatValue(normalized, "displayFormat", normalizeDisplayFormat(format));

  return Object.keys(normalized).length > 0 ? normalized : undefined;
}

export function cloneCellFormat(
  format?: Partial<CellFormat>,
): CellFormat | undefined {
  return normalizeCellFormat(format);
}

export function mergeCellFormats(
  current?: Partial<CellFormat>,
  patch?: Partial<CellFormat>,
): CellFormat | undefined {
  if (!current && !patch) return undefined;
  return normalizeCellFormat({
    ...current,
    ...patch,
  });
}

export function normalizeSheetCellFormats(sheet: Worksheet): void {
  for (const cell of Object.values(sheet.cells)) {
    cell.format = normalizeCellFormat(cell.format);
  }
}
