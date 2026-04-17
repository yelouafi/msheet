import { ErrorType, SpreadsheetError, isError } from "../core/errors";
import type { NumericBackend, NumericValue } from "../numeric";
import { isNumericValue } from "../numeric";
import {
  getArrayLikeScalarValue,
  getArrayLikeTopLeftValue,
  isArrayLikeValue,
  type FormulaResult,
} from "./reference-value";

export function coerceToNumeric(
  value: FormulaResult,
  numeric: NumericBackend,
): NumericValue | SpreadsheetError {
  if (isArrayLikeValue(value)) {
    const scalar = getArrayLikeScalarValue(value);
    return isError(scalar) ? scalar : coerceToNumeric(scalar, numeric);
  }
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

export function coerceToText(value: FormulaResult, numeric: NumericBackend): string {
  if (isArrayLikeValue(value)) {
    return coerceToText(getArrayLikeTopLeftValue(value), numeric);
  }
  if (value === null) return "";
  if (typeof value === "string") return value;
  if (typeof value === "number") return numeric.toCanonicalString(numeric.fromNumber(value));
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (isNumericValue(value)) return numeric.toCanonicalString(value);
  if (isError(value)) return value.toString();
  return "";
}

export function isTruthyValue(value: FormulaResult, numeric: NumericBackend): boolean {
  if (isArrayLikeValue(value)) {
    return isTruthyValue(getArrayLikeTopLeftValue(value), numeric);
  }
  if (value === null || value === "" || value === false) return false;
  if (typeof value === "number") return value !== 0;
  if (isNumericValue(value)) return !numeric.isZero(value);
  if (isError(value)) return true;
  return true;
}
