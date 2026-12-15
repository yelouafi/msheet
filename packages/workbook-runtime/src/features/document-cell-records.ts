import type {CellBlockCodec} from "../internal/cell-store-codec";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import type { CellStore } from "../internal/cell-store";
import { CellStoreBuilder } from "../internal/cell-store-builder";
import type { Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

type DocumentCellDecoder<T> = ((input: unknown) => T | Immutable<T>) | {
  write(input: unknown, builder: CellStoreBuilder<T>, row: number, col: number): void;
};

/** Rebuild one sparse store from logical document records. The supplied decoder
 * validates that store's payload; it receives no workbook or lifecycle authority.
 * Only the completed store escapes. Callers still validate cross-owner semantics. */
export function* planDocumentCellRecords<T>(input: unknown, grid: {readonly rows: number; readonly cols: number},
  decode: DocumentCellDecoder<T>, budget: CalculationBudget, codec: CellBlockCodec<T> = new PackedCellCodec<T>()): Generator<void, CellStore<T>, unknown> {
  if (![grid.rows, grid.cols].every(value => Number.isSafeInteger(value) && value > 0)) throw new TypeError("Invalid document grid.");
  if (!Array.isArray(input)) throw new TypeError("Expected document cell records.");
  budget.charge("maxMaterializedCells", input.length);
  const builder = new CellStoreBuilder<T>(codec);
  for (let index = 0; index < input.length; index++) {
    budget.charge("maxCellReads", 1);
    const item = Object.getOwnPropertyDescriptor(input, String(index));
    if (!item || !("value" in item) || !item.value || typeof item.value !== "object" || Array.isArray(item.value)) {
      throw new TypeError("Invalid document cell record.");
    }
    const prototype = Object.getPrototypeOf(item.value);
    if (prototype !== null && prototype !== Object.prototype) throw new TypeError("Document cell records must be plain data.");
    const fields = Object.getOwnPropertyDescriptors(item.value);
    if (Reflect.ownKeys(fields).some(key => typeof key !== "string" || !["row", "col", "data"].includes(key))
      || ["row", "col", "data"].some(key => !fields[key] || !("value" in fields[key]))) {
      throw new TypeError("Document cell records require row, col and data fields only.");
    }
    const row = fields.row.value, col = fields.col.value;
    if (![row, col].every(value => Number.isSafeInteger(value) && value >= 0)
      || row >= grid.rows || col >= grid.cols) throw new TypeError("Document cell lies outside its worksheet.");
    if (builder.has(row, col)) throw new TypeError("Duplicate document cell coordinate.");
    yield;
    if (typeof decode === "function") builder.add(row, col, decode(fields.data.value));
    else decode.write(fields.data.value, builder, row, col);
  }
  return yield* builder.planFinish();
}

export function prepareDocumentCellRecords<T>(input: unknown, grid: {readonly rows: number; readonly cols: number},
  decode: DocumentCellDecoder<T>, budget: CalculationBudget, codec: CellBlockCodec<T> = new PackedCellCodec<T>()): CellStore<T> {
  const plan = planDocumentCellRecords(input, grid, decode, budget, codec);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}
