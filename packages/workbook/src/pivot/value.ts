import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { isNumericValue } from "@msheet/core/numeric";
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
