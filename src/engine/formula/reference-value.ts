import type { CellValue } from "../core/types";
import { ErrorType, SpreadsheetError } from "../core/errors";

export interface FormulaReferenceValue {
  kind: "reference";
  sheet: string;
  startRow: number;
  startCol: number;
  height: number;
  width: number;
  values: CellValue[][];
}

export function createReferenceValue(
  value: Omit<FormulaReferenceValue, "kind">,
): FormulaReferenceValue {
  return {
    kind: "reference",
    ...value,
  };
}

export function isReferenceValue(value: unknown): value is FormulaReferenceValue {
  return (
    typeof value === "object"
    && value !== null
    && "kind" in value
    && (value as { kind?: unknown }).kind === "reference"
    && typeof (value as { sheet?: unknown }).sheet === "string"
    && typeof (value as { startRow?: unknown }).startRow === "number"
    && typeof (value as { startCol?: unknown }).startCol === "number"
    && typeof (value as { height?: unknown }).height === "number"
    && typeof (value as { width?: unknown }).width === "number"
    && Array.isArray((value as { values?: unknown }).values)
  );
}

export function getReferenceTopLeftValue(value: FormulaReferenceValue): CellValue {
  return value.values[0]?.[0] ?? null;
}

export function getReferenceScalarValue(
  value: FormulaReferenceValue,
): CellValue | SpreadsheetError {
  if (value.height !== 1 || value.width !== 1) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  return getReferenceTopLeftValue(value);
}

export function materializeFormulaResult(value: CellValue): CellValue {
  if (!isReferenceValue(value)) return value;
  return getReferenceScalarValue(value);
}
