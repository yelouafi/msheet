import {isCellCoordinate} from "@msheet/core/cell-address";
import type {CalculationDependencies} from "../model/calculation-dependencies";
import {cellDirectory, type CellBlock} from "./cell-store-root";
import {findNumeric, type NumericTree} from "./numeric-tree";
import {blockValue, consumeBlockPayload, deleteBlockOffset, hasBlockOffset, markBlockOffset, type CellBlockDraft} from "./cell-store-block";
import {planFinishCellBlocks, type CellBlockDrafts, type CellStore} from "./cell-store";
import {DependencyCellCodec, dependencyPayloadTrace, type DependencyPayloadDraft} from "./dependency-cell-codec";
import {captureDependencies, type TraceToken} from "./dependency-trace";
import type {Immutable} from "./owned-data";

/** Calculation-owned trace writes use the existing cell pages and publication
 * path. Untouched slots borrow sealed trace handles, never logical read graphs. */
export class NumericDependencyProjection {
  #base: CellStore<CalculationDependencies>;
  readonly #drafts: CellBlockDrafts<CalculationDependencies> = new Map();
  readonly #codec = new DependencyCellCodec();
  #closed = false;
  constructor(base: CellStore<CalculationDependencies>) {this.#base = base;}

  setTrace(row: number, col: number, token: TraceToken): void {
    this.#check(row, col);
    const draft = this.#draft(row, col);
    (draft.payload as DependencyPayloadDraft).writeTrace(row % 64, token);
    markBlockOffset(draft, row % 64);
  }
  delete(row: number, col: number): void {
    this.#check(row, col);
    const existing = this.#drafts.get(col)?.get(Math.floor(row / 64));
    const before = existing ?? this.#original(row, col);
    if (!before || !hasBlockOffset(before, row % 64)) return;
    deleteBlockOffset(existing ?? this.#draft(row, col), row % 64);
  }
  #original(row: number, col: number): Immutable<CellBlock<CalculationDependencies>> | undefined {
    const bands = findNumeric(cellDirectory(this.#base), col)?.value as NumericTree<CellBlock<CalculationDependencies>> | undefined;
    return bands ? findNumeric<CellBlock<CalculationDependencies>>(bands, Math.floor(row / 64))?.value : undefined;
  }
  #token(block: Immutable<CellBlock<CalculationDependencies>>, offset: number): TraceToken {
    return consumeBlockPayload(block, offset, dependencyPayloadTrace) ?? captureDependencies(blockValue(block, offset));
  }
  #draft(row: number, col: number): CellBlockDraft<CalculationDependencies> {
    let bands = this.#drafts.get(col);
    if (!bands) {bands = new Map(); this.#drafts.set(col, bands);}
    const band = Math.floor(row / 64);
    let draft = bands.get(band);
    if (!draft) {
      const base = this.#original(row, col), payload = this.#codec.createDraft();
      draft = {low: base?.low ?? 0, high: base?.high ?? 0, slots: [], base, payload};
      if (base) for (let offset = 0; offset < 64; offset++) if (hasBlockOffset(base, offset)) payload.writeTrace(offset, this.#token(base, offset));
      bands.set(band, draft);
    }
    return draft;
  }
  discard(): void {this.#closed = true; this.#drafts.clear(); this.#base = null;}
  planFinishCells(): Generator<void, CellStore<CalculationDependencies>> {
    if (this.#closed) throw Error("Numeric dependency projection is closed.");
    this.#closed = true;
    const drafts = this.#drafts, codec = this.#codec;
    let base = this.#base; this.#base = null;
    const cleanup = () => {drafts.clear(); base = null;};
    const plan = (function* () {
      let work = 0;
      try {
        for (const [col, bands] of drafts) {
          const originalBands = findNumeric(cellDirectory(base), col)?.value as NumericTree<CellBlock<CalculationDependencies>> | undefined;
          for (const [band, draft] of bands) {
            const original = originalBands ? findNumeric<CellBlock<CalculationDependencies>>(originalBands, band)?.value : undefined;
            let equal = !!original && original.low === draft.low && original.high === draft.high;
            for (let offset = 0; offset < 64; offset++) if (hasBlockOffset(draft, offset)) {
              if (++work % 128 === 0) yield;
              if (equal && (draft.payload as DependencyPayloadDraft).trace(offset) !==
                (consumeBlockPayload(original!, offset, dependencyPayloadTrace) ?? captureDependencies(blockValue(original!, offset)))) equal = false;
            }
            if (equal) bands.delete(band);
          }
          if (!bands.size) drafts.delete(col);
        }
        return yield* planFinishCellBlocks(base, drafts, codec);
      } finally {cleanup();}
    })();
    const stop = plan.return.bind(plan), fail = plan.throw.bind(plan);
    plan.return = value => {try {return stop(value);} finally {cleanup();}};
    plan.throw = error => {try {return fail(error);} finally {cleanup();}};
    return plan;
  }
  #check(row: number, col: number): void {
    if (this.#closed) throw Error("Numeric dependency projection is closed.");
    if (!isCellCoordinate(row, col)) throw RangeError("Invalid dependency coordinate.");
  }
}
