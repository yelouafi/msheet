import { isError } from "@msheet/core/errors";
import {
  isNumericValue,
  numericToApproxNumber,
} from "@msheet/core/numeric";
import type { CellData } from "@msheet/core/types";

export function cellValueToComparableNumber(cell: CellData | undefined): number | null {
  const value = cell?.value ?? null;
  if (typeof value === "number") return Number.isFinite(value) ? value : null;
  if (isNumericValue(value)) {
    const numeric = numericToApproxNumber(value);
    return Number.isFinite(numeric) ? numeric : null;
  }
  return null;
}

export function cellValueToComparableText(cell: CellData | undefined): string {
  const value = cell?.value ?? null;
  if (value === null) return "";
  if (typeof value === "string") return value;
  if (typeof value === "number") return Number.isFinite(value) ? String(value) : "";
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (isNumericValue(value)) return String(numericToApproxNumber(value));
  if (isError(value)) return value.toString();
  return "";
}

export function cellHasComparableContent(cell: CellData | undefined): boolean {
  return cellValueToComparableText(cell).length > 0;
}
