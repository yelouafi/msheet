import type { CellValue } from "@msheet/core/types";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import {isCellCoordinate} from "@msheet/core/cell-address";

export interface FormulaReferenceBounds {
  sheet: string;
  startRow: number;
  startCol: number;
  height: number;
  width: number;
}

export interface FormulaReferenceValue extends FormulaReferenceBounds {
  kind: "reference";
  values: CellValue[][];
}

type ReferenceReader = (bounds: FormulaReferenceBounds) => CellValue[][];
const blankTails = new WeakMap<object, number>();

/** Hosts mark rows from `start` on as one shared, frozen blank row. */
export function markBlankTail(values: CellValue[][], start: number): void {
  blankTails.set(values, start);
}

/** Optional fast path only: a copied or sliced array loses the mark. */
export function blankTailStart(values: readonly (readonly CellValue[])[]): number {
  return blankTails.get(values) ?? values.length;
}
const uniformTails = new WeakMap<object, {readonly rows: readonly (readonly CellValue[])[]; readonly start: number}>();

/** An array whose rows from `start` on are all `rows[start]` (one shared, frozen row).
 * `rows` holds only the distinct rows, so a whole column costs start + 1 rows; `.values`
 * is the dense array, built once on first access for consumers that do not know the tail. */
export function createUniformTailArrayValue(height: number, width: number, rows: readonly (readonly CellValue[])[], start: number): FormulaArrayValue {
  if (!Number.isSafeInteger(start) || start < 0 || start >= height || rows.length !== start + 1
    || !rows.every(row => row.length === width)) throw new RangeError("Invalid uniform tail");
  let values: CellValue[][] | undefined;
  const array: FormulaArrayValue = {kind: "array", height, width, get values() {
    if (values === undefined) {
      const dense = rows.slice() as CellValue[][];
      dense.length = height;
      dense.fill(rows[start] as CellValue[], start);
      if (rows[start].every(cell => cell === null)) markBlankTail(dense, start);
      values = dense;
    }
    return values;
  }};
  uniformTails.set(array, {rows, start});
  return array;
}

/** The distinct rows of a uniform-tail array, or undefined for any other value. */
export function uniformRows(value: unknown): {readonly rows: readonly (readonly CellValue[])[]; readonly start: number} | undefined {
  return typeof value === "object" && value !== null ? uniformTails.get(value) : undefined;
}

// These capabilities live only in an evaluation, never in workbook documents.
const referenceReaders = new WeakMap<object, ReferenceReader>();
const deferredMultiAreas = new WeakSet<object>();

/** Identify geometry without reading it. Ordinary .values access materializes
 * the full reference; selected consumers can retain a smaller reference. */
export function createDeferredReferenceValue(bounds: FormulaReferenceBounds, read: ReferenceReader): FormulaReferenceValue {
  const target = {sheet: bounds.sheet, startRow: bounds.startRow, startCol: bounds.startCol,
    height: bounds.height, width: bounds.width};
  if (!isCellCoordinate(target.startRow, target.startCol)
    || !Number.isSafeInteger(target.height) || target.height < 1
    || !Number.isSafeInteger(target.width) || target.width < 1
    || !isCellCoordinate(target.startRow + target.height - 1, target.startCol + target.width - 1))
    throw new RangeError("Invalid reference bounds");
  let values: CellValue[][] | undefined;
  const reader: ReferenceReader = selected => values === undefined ? read(selected)
    : values.slice(selected.startRow - target.startRow, selected.startRow - target.startRow + selected.height)
      .map(row => row.slice(selected.startCol - target.startCol, selected.startCol - target.startCol + selected.width));
  const reference: FormulaReferenceValue = {kind: "reference", ...target,
    get values() {return values ??= read(target);}};
  referenceReaders.set(reference, reader);
  return reference;
}

/** Rows of `reference` up to the host's extent (`EvalContext.getRangeExtent`, which
 * records the whole rectangle as read); every later row is blank. Without an
 * extent, or for a reference the host did not create lazily, all rows are read. */
export function readReferencePrefix(reference: FormulaReferenceValue,
  getRangeExtent: ((sheet: string, startRow: number, startCol: number, endRow: number, endCol: number) => number) | undefined,
): CellValue[][] {
  const read = referenceReaders.get(reference);
  if (!read || !getRangeExtent) return reference.values;
  const endRow = reference.startRow + reference.height - 1;
  const last = getRangeExtent(reference.sheet, reference.startRow, reference.startCol, endRow, reference.startCol + reference.width - 1);
  if (last >= endRow) return reference.values;
  // Explicit bounds: spreading the reference would run its full `values` read.
  return last < reference.startRow ? [] : read({sheet: reference.sheet, startRow: reference.startRow,
    startCol: reference.startCol, height: last - reference.startRow + 1, width: reference.width});
}

/** Selection keeps reference identity and does not populate a false full cache. */
export function selectReferenceCell(reference: FormulaReferenceValue, row: number, col: number): FormulaReferenceValue {
  if (!Number.isSafeInteger(row) || row < 0 || row >= reference.height
    || !Number.isSafeInteger(col) || col < 0 || col >= reference.width) throw new RangeError("Invalid reference selection");
  const bounds = {sheet: reference.sheet, startRow: reference.startRow + row,
    startCol: reference.startCol + col, height: 1, width: 1};
  const read = referenceReaders.get(reference);
  return read ? createDeferredReferenceValue(bounds, read)
    : createReferenceValue({...bounds, values: [[reference.values[row]?.[col] ?? null]]});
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

export function createDeferredMultiAreaReferenceValue(areas: readonly FormulaReferenceValue[]): FormulaMultiAreaReferenceValue {
  const retained = [...areas];
  let values: CellValue[][] | undefined;
  const reference: FormulaMultiAreaReferenceValue = {kind: "multiAreaReference", areas: retained,
    height: retained.reduce((height, area) => height + area.height * area.width, 0), width: 1,
    get values() {return values ??= createMultiAreaReferenceValue(retained).values;}};
  deferredMultiAreas.add(reference);
  return reference;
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
    && (referenceReaders.has(value) || Array.isArray((value as { values?: unknown }).values))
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
    && (uniformTails.has(value) || Array.isArray((value as { values?: unknown }).values))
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
    && (deferredMultiAreas.has(value) || Array.isArray((value as { values?: unknown }).values))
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
