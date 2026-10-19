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

/** A nonadjacent reference that preserves each area's sheet, bounds, and shape. */
export interface FormulaMultiAreaReferenceValue {
  kind: "multiAreaReference";
  areas: FormulaReferenceValue[];
  /** Compatibility projection for value-oriented functions. */
  height: number;
  width: number;
  values: CellValue[][];
}

export type FormulaResult =
  | CellValue
  | FormulaReferenceValue
  | FormulaArrayValue
  | FormulaMultiAreaReferenceValue;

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

export function createMultiAreaReferenceValue(
  areas: readonly FormulaReferenceValue[],
): FormulaMultiAreaReferenceValue {
  const clonedAreas = areas.map((area) => ({
    ...area,
    values: area.values.map((row) => [...row]),
  }));
  const values = clonedAreas.flatMap((area) => (
    area.values.flatMap((row) => row.map((value) => [value]))
  ));
  return {
    kind: "multiAreaReference",
    areas: clonedAreas,
    height: values.length,
    width: 1,
    values,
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

export function isMultiAreaReferenceValue(
  value: unknown,
): value is FormulaMultiAreaReferenceValue {
  return (
    typeof value === "object"
    && value !== null
    && "kind" in value
    && (value as { kind?: unknown }).kind === "multiAreaReference"
    && Array.isArray((value as { areas?: unknown }).areas)
    && Array.isArray((value as { values?: unknown }).values)
  );
}

export function isArrayLikeValue(
  value: unknown,
): value is FormulaReferenceValue | FormulaArrayValue | FormulaMultiAreaReferenceValue {
  return isReferenceValue(value) || isArrayValue(value) || isMultiAreaReferenceValue(value);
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
  value: FormulaReferenceValue | FormulaArrayValue | FormulaMultiAreaReferenceValue,
): CellValue {
  return value.values[0]?.[0] ?? null;
}

export function getArrayLikeScalarValue(
  value: FormulaReferenceValue | FormulaArrayValue | FormulaMultiAreaReferenceValue,
): CellValue | SpreadsheetError {
  if (isMultiAreaReferenceValue(value)) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  return isReferenceValue(value)
    ? getReferenceScalarValue(value)
    : getArrayScalarValue(value);
}

export function materializeFormulaResult(value: FormulaResult): CellValue {
  if (!isArrayLikeValue(value)) return value;
  return getArrayLikeScalarValue(value);
}

export function toArrayLikeResult(
  value: FormulaReferenceValue | FormulaArrayValue | FormulaMultiAreaReferenceValue,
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

/** Presentation travels with an evaluation outcome, never with its scalar value.
 * Each target corresponds to the same output position (scalar is [0][0]). */
export interface FormulaEvaluationResult {
  kind: "evaluation";
  value: FormulaResult;
  hyperlinkTargets?: (string | null)[][];
}
export function formulaValue(result: FormulaResult | FormulaEvaluationResult): FormulaResult {
  return result !== null && typeof result === "object" && "kind" in result && result.kind === "evaluation" ? result.value : result as FormulaResult;
}
export function formulaResult(result: FormulaResult | FormulaEvaluationResult): FormulaEvaluationResult {
  return result !== null && typeof result === "object" && "kind" in result && result.kind === "evaluation" ? result : {kind:"evaluation", value:result as FormulaResult};
}
