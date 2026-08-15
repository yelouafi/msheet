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

export function getPreparedCellInput(
  batch: PreparedCellInputBatch,
  index: number,
): string {
  return batch.inputDictionary[batch.inputIndexes[index] ?? 0] ?? "";
}
