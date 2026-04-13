import { isError } from "./core/errors";
import type { CellData, CellFormat, CellValue } from "./core/types";
import {
  formatNumericForDisplay,
  isNumericValue,
} from "./numeric";

export const DISPLAY_FORMAT_PLAIN_TEXT = "@";
export const DISPLAY_FORMAT_NUMBER = "#,##0.00";
export const DISPLAY_FORMAT_PERCENT = "0.00%";
export const DISPLAY_FORMAT_SCIENTIFIC = "0.00E+00";
export const DISPLAY_FORMAT_CURRENCY = "$#,##0.00";
export const DISPLAY_FORMAT_CURRENCY_ROUNDED = "$#,##0";

export function getCellDisplayFormat(
  format?: CellFormat,
): string | undefined {
  return format?.displayFormat;
}

export function getDisplayFormatLabel(
  displayFormat?: string,
): string {
  switch (displayFormat) {
    case undefined:
      return "Automatic";
    case DISPLAY_FORMAT_PLAIN_TEXT:
      return "Plain text";
    case DISPLAY_FORMAT_NUMBER:
      return "Number";
    case DISPLAY_FORMAT_PERCENT:
      return "Percent";
    case DISPLAY_FORMAT_SCIENTIFIC:
      return "Scientific";
    case DISPLAY_FORMAT_CURRENCY:
      return "Currency";
    case DISPLAY_FORMAT_CURRENCY_ROUNDED:
      return "Currency rounded";
    default:
      return "Custom";
  }
}

export function stepDisplayFormatFractionDigits(
  displayFormat: string | undefined,
  delta: number,
): string {
  if (delta === 0) {
    return displayFormat ?? DISPLAY_FORMAT_NUMBER;
  }

  const normalized = displayFormat === DISPLAY_FORMAT_PLAIN_TEXT
    ? DISPLAY_FORMAT_NUMBER
    : (displayFormat ?? DISPLAY_FORMAT_NUMBER);
  const nextScientific = normalized.match(/^(0+)(?:\.([#0]+))?E(\+?)(0+)$/i);

  if (nextScientific) {
    const [, integerPart, fractionPart = "", exponentSign = "", exponentDigits] = nextScientific;
    const fractionLength = Math.max(0, fractionPart.length + delta);
    return `${integerPart}${fractionLength > 0 ? `.${"0".repeat(fractionLength)}` : ""}E${exponentSign}${exponentDigits}`;
  }

  const nextStandard = normalized.match(/^([^#0,.E%]*)([#,0]+)(?:\.([#0]+))?(%?)$/);
  if (!nextStandard) return normalized;

  const [, prefix, integerPart, fractionPart = "", suffix] = nextStandard;
  const fractionLength = Math.max(0, fractionPart.length + delta);
  return `${prefix}${integerPart}${fractionLength > 0 ? `.${"0".repeat(fractionLength)}` : ""}${suffix}`;
}

export function formatCellScalarValue(
  value: CellValue,
  format?: CellFormat,
): string {
  if (value === null || value === undefined) return "";
  if (isError(value)) return value.toString();
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (isNumericValue(value)) {
    return formatNumericForDisplay(value, getCellDisplayFormat(format));
  }
  return String(value);
}

export function formatCellDisplayValue(
  cell: CellData | undefined,
): string {
  if (!cell) return "";
  return formatCellScalarValue(cell.value, cell.format);
}
