import type { CellValue } from "@msheet/core/types";
import { ErrorType, SpreadsheetError, isError } from "@msheet/core/errors";
import type { NumericBackend, NumericValue } from "@msheet/core/numeric";
import { isNumericValue } from "@msheet/core/numeric";
import {
  getArrayLikeScalarValue,
  getArrayLikeTopLeftValue,
  isArrayLikeValue,
  type FormulaResult,
} from "./reference-value";

export function coerceScalarToNumeric(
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

export function coerceToNumeric(
  value: FormulaResult,
  numeric: NumericBackend,
): NumericValue | SpreadsheetError {
  if (isArrayLikeValue(value)) {
    const scalar = getArrayLikeScalarValue(value);
    return isError(scalar) ? scalar : coerceScalarToNumeric(scalar, numeric);
  }
  return coerceScalarToNumeric(value, numeric);
}

export function coerceScalarToText(value: CellValue, numeric: NumericBackend): string {
  if (value === null) return "";
  if (typeof value === "string") return value;
  if (typeof value === "number") return numeric.toCanonicalString(numeric.fromNumber(value));
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (isNumericValue(value)) return numeric.toCanonicalString(value);
  if (isError(value)) return value.toString();
  return "";
}

export function coerceToText(value: FormulaResult, numeric: NumericBackend): string {
  if (isArrayLikeValue(value)) {
    return coerceScalarToText(getArrayLikeTopLeftValue(value), numeric);
  }
  return coerceScalarToText(value, numeric);
}

export function isTruthyCellValue(value: CellValue, numeric: NumericBackend): boolean {
  if (value === null || value === "" || value === false) return false;
  if (typeof value === "number") return value !== 0;
  if (isNumericValue(value)) return !numeric.isZero(value);
  if (isError(value)) return true;
  return true;
}

export function isTruthyValue(value: FormulaResult, numeric: NumericBackend): boolean {
  if (isArrayLikeValue(value)) {
    return isTruthyCellValue(getArrayLikeTopLeftValue(value), numeric);
  }
  return isTruthyCellValue(value, numeric);
}
