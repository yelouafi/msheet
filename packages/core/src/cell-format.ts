import {resolvedColorHex, normalizeColorSpec} from "@msheet/color";
import type {ResolvedCellFormat} from "./types";
import type {
  CellFormat,
  CellWrapStyle,
  ConcreteCellFormat,
  CellFormatDataBar,
  CellFormatIconSet,
  Worksheet,
} from "./types";

export const DEFAULT_CELL_FONT_SIZE = 13;
export const DEFAULT_CELL_HYPERLINK_TEXT_COLOR = "#0563c1";
export const MIN_CELL_FONT_SIZE = 6;
export const MAX_CELL_FONT_SIZE = 72;
export const MAX_CELL_INDENT = 15;
/** Text-control modes and alignment choices offered by menus, in menu order. */
export const CELL_WRAP_STYLES: readonly CellWrapStyle[] = Object.freeze(["overflow", "wrap", "clip"]);
export const CELL_HORIZONTAL_ALIGNS = Object.freeze(["left", "center", "right"] as const);
export const CELL_VERTICAL_ALIGNS: readonly NonNullable<CellFormat["verticalAlign"]>[] = Object.freeze(["top", "middle", "bottom"]);

/**
 * Canonical patch for removing every durable cell-format field.
 *
 * The mapped type is intentionally exhaustive: adding a field to `CellFormat`
 * fails compilation until its clear behavior is represented here.
 */
export const CLEAR_CELL_FORMAT_PATCH = Object.freeze({
  bold: undefined,
  italic: undefined,
  underline: undefined,
  strikethrough: undefined,
  fontFamily: undefined,
  fontSize: undefined,
  textColor: undefined,
  bgColor: undefined,
  align: undefined,
  verticalAlign: undefined,
  wrapStyle: undefined,
  indent: undefined,
  displayFormat: undefined,
  displayFormatSource: undefined,
  locked: undefined,
  hiddenFormula: undefined,
  dataBar: undefined,
  iconSet: undefined,
} satisfies Record<keyof CellFormat, void>);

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
  // Number-format source whitespace is semantic: trimming an escaped or padding
  // space can leave a dangling operator in XLSX. Only blank drafts are cleared.
  return format.displayFormat?.trim() ? format.displayFormat : undefined;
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

type CellFormatFieldNormalizers = {
  [Field in keyof CellFormat]-?: (
    format: Partial<CellFormat>,
  ) => CellFormat[Field] | undefined;
};

/** Runtime normalization policy, exhaustive over every durable format field. */
const CELL_FORMAT_FIELD_NORMALIZERS = {
  bold: (format) => format.bold,
  italic: (format) => format.italic,
  underline: (format) => format.underline,
  strikethrough: (format) => format.strikethrough,
  fontFamily: (format) => normalizeFontFamily(format),
  fontSize: (format) => normalizeCellFontSize(format.fontSize),
  textColor: (format) => format.textColor,
  bgColor: (format) => format.bgColor,
  align: (format) => format.align,
  verticalAlign: (format) => format.verticalAlign,
  wrapStyle: (format) => format.wrapStyle,
  indent: (format) => normalizeCellIndent(format.indent),
  displayFormat: (format) => normalizeDisplayFormat(format),
  displayFormatSource: (format) => normalizeDisplayFormat(format)
    ? normalizeDisplayFormatSource(format)
    : undefined,
  locked: (format) => typeof format.locked === "boolean"
    ? format.locked
    : undefined,
  hiddenFormula: (format) => typeof format.hiddenFormula === "boolean"
    ? format.hiddenFormula
    : undefined,
  dataBar: (format) => normalizeDataBarFormat(format.dataBar),
  iconSet: (format) => normalizeIconSetFormat(format.iconSet),
} satisfies CellFormatFieldNormalizers;

type CellFormatField = keyof typeof CELL_FORMAT_FIELD_NORMALIZERS;

const CELL_FORMAT_FIELDS = Object.keys(
  CELL_FORMAT_FIELD_NORMALIZERS,
) as CellFormatField[];

function normalizeCellFormatField<Field extends CellFormatField>(
  field: Field,
  format: Partial<CellFormat>,
): CellFormat[Field] | undefined {
  const normalize = CELL_FORMAT_FIELD_NORMALIZERS[field] as (
    candidate: Partial<CellFormat>,
  ) => CellFormat[Field] | undefined;
  return normalize(format);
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
  for (const field of CELL_FORMAT_FIELDS) {
    setFormatValue(normalized, field, normalizeCellFormatField(field, format));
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

/** Concrete conditional-rule style boundary; ordinary authored cells accept links. */
export function normalizeConcreteCellFormat(input?: Partial<ConcreteCellFormat>): ConcreteCellFormat | undefined {
  if (input && [input.textColor, input.bgColor].some(color => color !== undefined && typeof color !== "string"))
    throw new TypeError("Conditional-format rule colors must be concrete RGB.");
  if (!input) return undefined;
  return normalizeCellFormat({...input,
    ...(input.textColor === undefined ? {} : {textColor: normalizeColorSpec(input.textColor)}),
    ...(input.bgColor === undefined ? {} : {bgColor: normalizeColorSpec(input.bgColor)})}) as ConcreteCellFormat | undefined;
}

/** Explicit presentation boundary from effective values to CSS/formatting colors. */
export function presentCellFormat(format?: Readonly<ResolvedCellFormat>): ConcreteCellFormat | undefined {
  if (!format) return undefined;
  const {textColor, bgColor, ...rest} = format;
  return {...rest, ...(textColor ? {textColor: resolvedColorHex(textColor)} : {}), ...(bgColor ? {bgColor: resolvedColorHex(bgColor)} : {})};
}

/** Excel 16.114.1 (2026-11-03): fills/borders alone permit overflow (rows 1, 5–9),
 * but ="", literal "", and zero hidden by # or ;;; block (rows 2–4).
 * Number/date formats on empty cells permit overflow; hidden table headers do too. */
export function blocksTextOverflow(cell: {
  isMerged: boolean;
  hasContent: boolean;
  hidden?: boolean;
  hasDataBar?: boolean;
  hasIconSet?: boolean;
  hasCheckbox?: boolean;
  isRunFollower?: boolean;
}): boolean {
  return cell.isMerged || !cell.hidden && (cell.hasContent || cell.isRunFollower || Boolean(cell.hasDataBar || cell.hasIconSet || cell.hasCheckbox));
}
