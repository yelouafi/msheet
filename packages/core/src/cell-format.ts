import type {
  CellFormat,
  CellFormatDataBar,
  CellFormatIconSet,
  Worksheet,
} from "./types";

export const DEFAULT_CELL_FONT_SIZE = 13;
export const MIN_CELL_FONT_SIZE = 6;
export const MAX_CELL_FONT_SIZE = 72;
export const MAX_CELL_INDENT = 15;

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

function normalizeDisplayFormatSource(
  format: Partial<CellFormat>,
): CellFormat["displayFormatSource"] | undefined {
  return format.displayFormatSource === "auto" ? "auto" : undefined;
}

function normalizeFontFamily(format: Partial<CellFormat>): string | undefined {
  const trimmed = format.fontFamily?.trim();
  return trimmed ? trimmed : undefined;
}

function normalizeDataBarFormat(
  dataBar: Partial<CellFormatDataBar> | undefined,
): CellFormatDataBar | undefined {
  if (!dataBar) return undefined;

  const color = dataBar.color?.trim();
  const axisColor = dataBar.axisColor?.trim();
  const ratio = dataBar.ratio;
  const axisRatio = dataBar.axisRatio;
  if (!color) return undefined;
  if (!axisColor) return undefined;
  if (typeof ratio !== "number" || !Number.isFinite(ratio)) return undefined;
  if (typeof axisRatio !== "number" || !Number.isFinite(axisRatio)) return undefined;

  return {
    color,
    ratio: Math.max(0, Math.min(1, ratio)),
    axisRatio: Math.max(0, Math.min(1, axisRatio)),
    axisColor,
    direction: dataBar.direction === "negative" ? "negative" : "positive",
    showValue: dataBar.showValue !== false,
  };
}

const ICON_SET_IDS = new Set<CellFormatIconSet["iconSet"]>([
  "3Arrows",
  "3ArrowsGray",
  "3TrafficLights1",
  "3TrafficLights2",
]);

function normalizeIconSetFormat(
  iconSet: Partial<CellFormatIconSet> | undefined,
): CellFormatIconSet | undefined {
  if (!iconSet || !ICON_SET_IDS.has(iconSet.iconSet as CellFormatIconSet["iconSet"])) {
    return undefined;
  }
  if (iconSet.iconIndex !== 0 && iconSet.iconIndex !== 1 && iconSet.iconIndex !== 2) {
    return undefined;
  }
  return {
    iconSet: iconSet.iconSet as CellFormatIconSet["iconSet"],
    iconIndex: iconSet.iconIndex,
    showValue: iconSet.showValue !== false,
  };
}

export function normalizeCellFontSize(fontSize: number | undefined): number | undefined {
  if (fontSize === undefined || !Number.isFinite(fontSize)) return undefined;
  return Math.min(MAX_CELL_FONT_SIZE, Math.max(MIN_CELL_FONT_SIZE, Math.round(fontSize)));
}

export function normalizeCellIndent(indent: number | undefined): number | undefined {
  if (indent === undefined || !Number.isFinite(indent)) return undefined;
  return Math.min(MAX_CELL_INDENT, Math.max(0, Math.round(indent)));
}

export function normalizeCellFormat(
  format?: Partial<CellFormat>,
): CellFormat | undefined {
  if (!format) return undefined;

  const normalized: CellFormat = {};
  const displayFormat = normalizeDisplayFormat(format);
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
  setFormatValue(normalized, "indent", normalizeCellIndent(format.indent));
  setFormatValue(normalized, "displayFormat", displayFormat);
  setFormatValue(normalized, "locked", typeof format.locked === "boolean" ? format.locked : undefined);
  setFormatValue(
    normalized,
    "hiddenFormula",
    typeof format.hiddenFormula === "boolean" ? format.hiddenFormula : undefined,
  );
  setFormatValue(normalized, "dataBar", normalizeDataBarFormat(format.dataBar));
  setFormatValue(normalized, "iconSet", normalizeIconSetFormat(format.iconSet));
  if (displayFormat) {
    setFormatValue(normalized, "displayFormatSource", normalizeDisplayFormatSource(format));
  }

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
  const merged: Partial<CellFormat> = {
    ...current,
    ...patch,
  };

  if (patch && Object.prototype.hasOwnProperty.call(patch, "displayFormat")) {
    if (patch.displayFormat === undefined) {
      merged.displayFormat = undefined;
      merged.displayFormatSource = undefined;
    } else if (!Object.prototype.hasOwnProperty.call(patch, "displayFormatSource")) {
      merged.displayFormatSource = undefined;
    }
  }

  return normalizeCellFormat(merged);
}

export function normalizeSheetCellFormats(sheet: Worksheet): void {
  for (const cell of Object.values(sheet.cells)) {
    cell.format = normalizeCellFormat(cell.format);
  }
}
