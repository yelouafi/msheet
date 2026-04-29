import type { CellValue } from "@msheet/core/types";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";

export interface FormulaReferenceValue {
  kind: "reference";
  sheet: string;
  startRow: number;
  startCol: number;
  height: number;
  width: number;
  values: CellValue[][];
}

export interface FormulaArrayValue {
  kind: "array";
  height: number;
  width: number;
  values: CellValue[][];
}

export type FormulaResult = CellValue | FormulaReferenceValue | FormulaArrayValue;

export function createReferenceValue(
  value: Omit<FormulaReferenceValue, "kind">,
): FormulaReferenceValue {
  return {
    kind: "reference",
    ...value,
  };
}

export function createArrayValue(
  value: Omit<FormulaArrayValue, "kind">,
): FormulaArrayValue {
  return {
    kind: "array",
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

export function isArrayValue(value: unknown): value is FormulaArrayValue {
  return (
    typeof value === "object"
    && value !== null
    && "kind" in value
    && (value as { kind?: unknown }).kind === "array"
    && typeof (value as { height?: unknown }).height === "number"
    && typeof (value as { width?: unknown }).width === "number"
    && Array.isArray((value as { values?: unknown }).values)
  );
}

export function isArrayLikeValue(
  value: unknown,
): value is FormulaReferenceValue | FormulaArrayValue {
  return isReferenceValue(value) || isArrayValue(value);
}

export function getReferenceTopLeftValue(value: FormulaReferenceValue): CellValue {
  return value.values[0]?.[0] ?? null;
}

export function getArrayTopLeftValue(value: FormulaArrayValue): CellValue {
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

export function getArrayScalarValue(
  value: FormulaArrayValue,
): CellValue | SpreadsheetError {
  if (value.height !== 1 || value.width !== 1) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  return getArrayTopLeftValue(value);
}

export function getArrayLikeTopLeftValue(
  value: FormulaReferenceValue | FormulaArrayValue,
): CellValue {
  return isReferenceValue(value)
    ? getReferenceTopLeftValue(value)
    : getArrayTopLeftValue(value);
}

export function getArrayLikeScalarValue(
  value: FormulaReferenceValue | FormulaArrayValue,
): CellValue | SpreadsheetError {
  return isReferenceValue(value)
    ? getReferenceScalarValue(value)
    : getArrayScalarValue(value);
}

export function materializeFormulaResult(value: FormulaResult): CellValue {
  if (!isArrayLikeValue(value)) return value;
  return getArrayLikeScalarValue(value);
}

export function toArrayLikeResult(
  value: FormulaReferenceValue | FormulaArrayValue,
): {
  height: number;
  width: number;
  values: CellValue[][];
} {
  return {
    height: value.height,
    width: value.width,
    values: value.values,
  };
}
