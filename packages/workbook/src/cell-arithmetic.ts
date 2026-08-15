import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import {
  isNumericValue,
  type NumericBackend,
  type NumericValue,
} from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";

export type WorkbookCellArithmeticOperation =
  | "add"
  | "subtract"
  | "multiply"
  | "divide";

function cloneSpreadsheetError(error: SpreadsheetError): SpreadsheetError {
  return new SpreadsheetError(error.type, error.message);
}

function coerceArithmeticOperand(
  value: CellValue | undefined,
  numeric: NumericBackend,
): NumericValue | SpreadsheetError {
  if (value instanceof SpreadsheetError) return cloneSpreadsheetError(value);
  if (value === null || value === undefined) return numeric.fromNumber(0);
  if (isNumericValue(value)) return value;
  return new SpreadsheetError(ErrorType.VALUE);
}

/**
 * Combines the durable values of a destination cell and a pasted cell.
 * Blank operands use spreadsheet arithmetic's zero semantics; non-numeric
 * operands produce #VALUE!, and division by zero produces #DIV/0!.
 */
export function applyWorkbookCellArithmeticOperation(
  destination: CellValue | undefined,
  source: CellValue | undefined,
  operation: WorkbookCellArithmeticOperation,
  numeric: NumericBackend,
): CellValue {
  const left = coerceArithmeticOperand(destination, numeric);
  if (left instanceof SpreadsheetError) return left;
  const right = coerceArithmeticOperand(source, numeric);
  if (right instanceof SpreadsheetError) return right;

  if (operation === "divide" && numeric.isZero(right)) {
    return new SpreadsheetError(ErrorType.DIV0);
  }

  try {
    switch (operation) {
      case "add":
        return numeric.add(left, right);
      case "subtract":
        return numeric.sub(left, right);
      case "multiply":
        return numeric.mul(left, right);
      case "divide":
        return numeric.div(left, right);
    }
  } catch {
    return new SpreadsheetError(ErrorType.NUM);
  }
}
