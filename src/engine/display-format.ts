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
export const DISPLAY_FORMAT_DATE = "m/d/yyyy";
export const DISPLAY_FORMAT_TIME = "h:mm:ss AM/PM";
export const DISPLAY_FORMAT_DATE_TIME = "m/d/yyyy hh:mm:ss";
export const DISPLAY_FORMAT_DURATION = "[h]:mm:ss";

const SECONDS_PER_DAY = 24 * 60 * 60;
const MILLISECONDS_PER_DAY = SECONDS_PER_DAY * 1000;
const SPREADSHEET_EPOCH_UTC_MS = Date.UTC(1899, 11, 30);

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
    case DISPLAY_FORMAT_DATE:
      return "Date";
    case DISPLAY_FORMAT_TIME:
      return "Time";
    case DISPLAY_FORMAT_DATE_TIME:
      return "Date time";
    case DISPLAY_FORMAT_DURATION:
      return "Duration";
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

function pad2(value: number): string {
  return String(value).padStart(2, "0");
}

function getSerialDateParts(serialValue: number) {
  const totalSeconds = Math.round(serialValue * SECONDS_PER_DAY);
  const dayOffset = Math.floor(totalSeconds / SECONDS_PER_DAY);
  const secondsIntoDay = totalSeconds - (dayOffset * SECONDS_PER_DAY);
  const date = new Date(SPREADSHEET_EPOCH_UTC_MS + (dayOffset * MILLISECONDS_PER_DAY));

  return {
    month: date.getUTCMonth() + 1,
    day: date.getUTCDate(),
    year: date.getUTCFullYear(),
    hours24: Math.floor(secondsIntoDay / 3600),
    minutes: Math.floor((secondsIntoDay % 3600) / 60),
    seconds: secondsIntoDay % 60,
  };
}

function formatDateSerial(serialValue: number): string {
  const { month, day, year } = getSerialDateParts(serialValue);
  return `${month}/${day}/${year}`;
}

function formatTimeSerial(serialValue: number): string {
  const { hours24, minutes, seconds } = getSerialDateParts(serialValue);
  const meridiem = hours24 >= 12 ? "PM" : "AM";
  const hours12 = hours24 % 12 || 12;
  return `${hours12}:${pad2(minutes)}:${pad2(seconds)} ${meridiem}`;
}

function formatDateTimeSerial(serialValue: number): string {
  const { month, day, year, hours24, minutes, seconds } = getSerialDateParts(serialValue);
  return `${month}/${day}/${year} ${hours24}:${pad2(minutes)}:${pad2(seconds)}`;
}

function formatDurationSerial(serialValue: number): string {
  const sign = serialValue < 0 ? "-" : "";
  const totalSeconds = Math.round(Math.abs(serialValue) * SECONDS_PER_DAY);
  const hours = Math.floor(totalSeconds / 3600);
  const minutes = Math.floor((totalSeconds % 3600) / 60);
  const seconds = totalSeconds % 60;
  return `${sign}${hours}:${pad2(minutes)}:${pad2(seconds)}`;
}

function formatTemporalSerial(
  serialValue: number,
  displayFormat: string,
): string | null {
  switch (displayFormat) {
    case DISPLAY_FORMAT_DATE:
      return formatDateSerial(serialValue);
    case DISPLAY_FORMAT_TIME:
      return formatTimeSerial(serialValue);
    case DISPLAY_FORMAT_DATE_TIME:
      return formatDateTimeSerial(serialValue);
    case DISPLAY_FORMAT_DURATION:
      return formatDurationSerial(serialValue);
    default:
      return null;
  }
}

export function formatCellScalarValue(
  value: CellValue,
  format?: CellFormat,
): string {
  if (value === null || value === undefined) return "";
  if (isError(value)) return value.toString();
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (isNumericValue(value)) {
    const displayFormat = getCellDisplayFormat(format);
    if (displayFormat) {
      const temporal = formatTemporalSerial(value.value, displayFormat);
      if (temporal !== null) return temporal;
    }
    return formatNumericForDisplay(value, displayFormat);
  }
  return String(value);
}

export function formatCellDisplayValue(
  cell: CellData | undefined,
): string {
  if (!cell) return "";
  return formatCellScalarValue(cell.value, cell.format);
}
