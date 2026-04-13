import { isError } from "../engine/core/errors";
import type { CellData, CellValue } from "../engine/core/types";
import {
  formatCellDisplay as resolveCellDisplay,
  type FormattedCellDisplay,
} from "../engine/display-format";
import { isNumericValue } from "../engine/numeric";
import type { DateOrderPreference } from "../engine/temporal";

const DISPLAY_CACHE_LIMIT = 4096;
const displayCache = new Map<string, FormattedCellDisplay>();

function getCellValueCacheToken(value: CellValue): string {
  if (value === null || value === undefined) return "null";
  if (typeof value === "string") return `s:${value}`;
  if (typeof value === "boolean") return `b:${value ? "1" : "0"}`;
  if (isError(value)) return `e:${value.toString()}`;
  if (isNumericValue(value)) return `n:${value.value}`;
  return `u:${String(value)}`;
}

function getDisplayCacheKey(
  cell: CellData,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  thousandsSeparator = "",
): string {
  return JSON.stringify([
    locale ?? "",
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
    cell.input,
    cell.format?.displayFormat ?? "",
    getCellValueCacheToken(cell.value),
  ]);
}

function cacheDisplayResult(
  key: string,
  value: FormattedCellDisplay,
): FormattedCellDisplay {
  if (displayCache.size >= DISPLAY_CACHE_LIMIT) {
    displayCache.clear();
  }
  displayCache.set(key, value);
  return value;
}

export function formatCellDisplay(
  cell: CellData | undefined,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  thousandsSeparator = "",
): FormattedCellDisplay {
  if (!cell) {
    return { text: "" };
  }

  const key = getDisplayCacheKey(
    cell,
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
  );
  const cached = displayCache.get(key);
  if (cached) return cached;

  return cacheDisplayResult(
    key,
    resolveCellDisplay(
      cell,
      locale,
      dateOrderPreference,
      decimalSeparator,
      thousandsSeparator,
    ),
  );
}

export function formatCellValue(
  cell: CellData | undefined,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  thousandsSeparator = "",
): string {
  return formatCellDisplay(
    cell,
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
  ).text;
}

export function getCellDisplayColor(
  cell: CellData | undefined,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  thousandsSeparator = "",
): string | undefined {
  return formatCellDisplay(
    cell,
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
  ).color;
}
