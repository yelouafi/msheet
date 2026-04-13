import type { CellValue } from "../core/types";
import { ErrorType, SpreadsheetError, isError } from "../core/errors";
import type { NumericBackend, NumericValue } from "../numeric";
import { isNumericValue } from "../numeric";

export function coerceToNumeric(
  value: CellValue,
  numeric: NumericBackend,
): NumericValue | SpreadsheetError {
  if (isError(value)) return value;
  if (typeof value === "number") return numeric.fromNumber(value);
  if (isNumericValue(value)) return value;
  if (typeof value === "boolean") return numeric.fromNumber(value ? 1 : 0);
  if (typeof value === "string") {
    if (value.trim() === "") return numeric.fromNumber(0);
    const parsed = numeric.parseText(value);
    return parsed ?? new SpreadsheetError(ErrorType.VALUE);
  }
  return numeric.fromNumber(0);
}

export function coerceToText(value: CellValue, numeric: NumericBackend): string {
  if (value === null) return "";
  if (typeof value === "string") return value;
  if (typeof value === "number") return numeric.toCanonicalString(numeric.fromNumber(value));
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (isNumericValue(value)) return numeric.toCanonicalString(value);
  if (isError(value)) return value.toString();
  return "";
}

export function isTruthyValue(value: CellValue, numeric: NumericBackend): boolean {
  if (value === null || value === "" || value === false) return false;
  if (typeof value === "number") return value !== 0;
  if (isNumericValue(value)) return !numeric.isZero(value);
  if (isError(value)) return true;
  return true;
}
