import { cloneCellFormat } from "@msheet/core/cell-format";
import type { CellFormat } from "@msheet/core/types";

export const PREPARED_CELL_INPUT_KIND = {
  blank: 0,
  formula: 1,
  text: 2,
  number: 3,
  boolean: 4,
  temporal: 5,
} as const;

/** Compact, worker-transferable representation of parsed rectangular input. */
export interface PreparedCellInputBatch {
  columnCount: number;
  formats: Record<number, CellFormat>;
  fractionDigits: Uint16Array;
  inputDictionary: string[];
  inputIndexes: Uint32Array;
  kinds: Uint8Array;
  numericValues: Float64Array;
  rowLengths: Uint32Array;
  sourceFlags: Uint8Array;
  temporalKinds: Uint8Array;
}

export interface OwnedPreparedCellInputCommand {
  start: { row: number; col: number };
  batch: PreparedCellInputBatch;
}

function assertTypedArray<ArrayType>(
  value: unknown,
  constructor: { new (value: ArrayLike<number>): ArrayType },
  field: string,
): asserts value is ArrayType {
  if (!(value instanceof constructor)) {
    throw new TypeError(`Prepared cell input ${field} must be a typed array.`);
  }
}

function arePlainValuesEqual(left: unknown, right: unknown): boolean {
  if (Object.is(left, right)) return true;
  if (Array.isArray(left) || Array.isArray(right)) {
    return Array.isArray(left)
      && Array.isArray(right)
      && left.length === right.length
      && left.every((entry, index) => arePlainValuesEqual(entry, right[index]));
  }
  if (
    typeof left !== "object"
    || left === null
    || typeof right !== "object"
    || right === null
  ) return false;
  const leftRecord = left as Record<string, unknown>;
  const rightRecord = right as Record<string, unknown>;
  const leftKeys = Object.keys(leftRecord).filter((key) => leftRecord[key] !== undefined);
  const rightKeys = Object.keys(rightRecord).filter((key) => rightRecord[key] !== undefined);
  return leftKeys.length === rightKeys.length
    && leftKeys.every((key) => (
      Object.prototype.hasOwnProperty.call(rightRecord, key)
      && arePlainValuesEqual(leftRecord[key], rightRecord[key])
    ));
}

/** Validates and detaches a prepared batch retained by an incremental task. */
export function createOwnedPreparedCellInputBatch(
  batch: PreparedCellInputBatch,
): PreparedCellInputBatch {
  if (typeof batch !== "object" || batch === null || Array.isArray(batch)) {
    throw new TypeError("Prepared cell input batch must be an object.");
  }
  if (!Number.isSafeInteger(batch.columnCount) || batch.columnCount < 0) {
    throw new TypeError("Prepared cell input columnCount must be a non-negative integer.");
  }
  if (
    !Array.isArray(batch.inputDictionary)
    || batch.inputDictionary.some((input) => typeof input !== "string")
  ) {
    throw new TypeError("Prepared cell input dictionary must contain only strings.");
  }

  assertTypedArray(batch.rowLengths, Uint32Array, "rowLengths");
  assertTypedArray(batch.fractionDigits, Uint16Array, "fractionDigits");
  assertTypedArray(batch.inputIndexes, Uint32Array, "inputIndexes");
  assertTypedArray(batch.kinds, Uint8Array, "kinds");
  assertTypedArray(batch.numericValues, Float64Array, "numericValues");
  assertTypedArray(batch.sourceFlags, Uint8Array, "sourceFlags");
  assertTypedArray(batch.temporalKinds, Uint8Array, "temporalKinds");

  let cellCount = 0;
  for (const rowLength of batch.rowLengths) {
    if (rowLength > batch.columnCount) {
      throw new TypeError("Prepared cell input row length exceeds columnCount.");
    }
    cellCount += rowLength;
    if (!Number.isSafeInteger(cellCount)) {
      throw new TypeError("Prepared cell input cell count is too large.");
    }
  }
  for (const [field, values] of Object.entries({
    fractionDigits: batch.fractionDigits,
    inputIndexes: batch.inputIndexes,
    kinds: batch.kinds,
    numericValues: batch.numericValues,
    sourceFlags: batch.sourceFlags,
    temporalKinds: batch.temporalKinds,
  })) {
    if (values.length !== cellCount) {
      throw new TypeError(`Prepared cell input ${field} length must match its rows.`);
    }
  }
  for (let index = 0; index < cellCount; index += 1) {
    const kind = batch.kinds[index]!;
    if (kind > PREPARED_CELL_INPUT_KIND.temporal) {
      throw new TypeError(`Prepared cell input kind at index ${index} is invalid.`);
    }
    if (batch.inputIndexes[index]! >= batch.inputDictionary.length) {
      throw new TypeError(`Prepared cell input dictionary index ${index} is invalid.`);
    }
    if (
      (kind === PREPARED_CELL_INPUT_KIND.number
        || kind === PREPARED_CELL_INPUT_KIND.temporal)
      && !Number.isFinite(batch.numericValues[index])
    ) {
      throw new TypeError(`Prepared cell input numeric value at index ${index} is invalid.`);
    }
    if (
      (kind === PREPARED_CELL_INPUT_KIND.number
        || kind === PREPARED_CELL_INPUT_KIND.boolean)
      && batch.sourceFlags[index]! > 1
    ) {
      throw new TypeError(`Prepared cell input source flag at index ${index} is invalid.`);
    }
    if (
      kind === PREPARED_CELL_INPUT_KIND.temporal
      && (batch.temporalKinds[index]! < 1 || batch.temporalKinds[index]! > 3)
    ) {
      throw new TypeError(`Prepared cell input temporal kind at index ${index} is invalid.`);
    }
  }

  if (
    typeof batch.formats !== "object"
    || batch.formats === null
    || Array.isArray(batch.formats)
  ) {
    throw new TypeError("Prepared cell input formats must be an object.");
  }
  const formats: Record<number, CellFormat> = {};
  for (const [rawIndex, format] of Object.entries(batch.formats)) {
    const index = Number(rawIndex);
    if (!Number.isSafeInteger(index) || index < 0 || index >= cellCount) {
      throw new TypeError(`Prepared cell input format index "${rawIndex}" is invalid.`);
    }
    if (typeof format !== "object" || format === null || Array.isArray(format)) {
      throw new TypeError(`Prepared cell input format at index ${index} is invalid.`);
    }
    const ownedFormat = cloneCellFormat(format);
    if (!ownedFormat || !arePlainValuesEqual(format, ownedFormat)) {
      throw new TypeError(`Prepared cell input format at index ${index} is invalid.`);
    }
    formats[index] = ownedFormat;
  }

  return {
    columnCount: batch.columnCount,
    formats,
    fractionDigits: batch.fractionDigits.slice(),
    inputDictionary: [...batch.inputDictionary],
    inputIndexes: batch.inputIndexes.slice(),
    kinds: batch.kinds.slice(),
    numericValues: batch.numericValues.slice(),
    rowLengths: batch.rowLengths.slice(),
    sourceFlags: batch.sourceFlags.slice(),
    temporalKinds: batch.temporalKinds.slice(),
  };
}

/** Canonical validator/ownership boundary for every prepared-cell writer. */
export function createOwnedPreparedCellInputCommand(
  start: { row: number; col: number },
  batch: PreparedCellInputBatch,
): OwnedPreparedCellInputCommand {
  if (
    typeof start !== "object"
    || start === null
    || !Number.isSafeInteger(start.row)
    || start.row < 0
    || !Number.isSafeInteger(start.col)
    || start.col < 0
  ) {
    throw new TypeError("Prepared cell input start must be a non-negative integer coordinate.");
  }
  const ownedBatch = createOwnedPreparedCellInputBatch(batch);
  if (
    ownedBatch.rowLengths.length > 0
    && !Number.isSafeInteger(start.row + ownedBatch.rowLengths.length - 1)
  ) {
    throw new TypeError("Prepared cell input row coordinates exceed the supported range.");
  }
  if (
    ownedBatch.columnCount > 0
    && !Number.isSafeInteger(start.col + ownedBatch.columnCount - 1)
  ) {
    throw new TypeError("Prepared cell input column coordinates exceed the supported range.");
  }
  return {
    start: { row: start.row, col: start.col },
    batch: ownedBatch,
  };
}

export function getPreparedCellInput(
  batch: PreparedCellInputBatch,
  index: number,
): string {
  return batch.inputDictionary[batch.inputIndexes[index] ?? 0] ?? "";
}
