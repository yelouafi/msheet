import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import {
  isNumericValue,
  type NumericBackend,
} from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";

export function clonePivotCellValue(value: CellValue): CellValue {
  if (isSpreadsheetErrorLike(value)) {
    return new SpreadsheetError(value.type, value.message);
  }
  if (isNumericValue(value)) {
    return { ...value };
  }
  return value;
}

export function createPivotCellValueKey(
  value: CellValue,
  numericBackend: NumericBackend,
): string {
  if (value === null) return "blank";
  if (isNumericValue(value)) {
    return `number:${numericBackend.toCanonicalString(value)}`;
  }
  if (typeof value === "string") return `string:${value.length}:${value}`;
  if (typeof value === "boolean") return `boolean:${value ? "true" : "false"}`;
  return `error:${value.type}`;
}

export function arePivotCellValuesEqual(
  left: CellValue,
  right: CellValue,
  numericBackend: NumericBackend,
): boolean {
  return createPivotCellValueKey(left, numericBackend)
    === createPivotCellValueKey(right, numericBackend);
}

function isSpreadsheetErrorLike(
  value: CellValue,
): value is SpreadsheetError {
  if (value instanceof SpreadsheetError) return true;
  if (typeof value !== "object" || value === null || !("type" in value)) {
    return false;
  }
  return Object.values(ErrorType).includes(
    (value as { type: ErrorType }).type,
  );
}
