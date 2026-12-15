import type {GraphCapture} from "./packed-graph";
import type {CellBlockCodec} from "./cell-store-codec";
import {ownData, type Immutable} from "./owned-data";
import {assertIndex} from "./numeric-tree";
import {planFinishCellBlocks, type CellBlockDrafts, type CellStore} from "./cell-store";
import {draftCellBlock, hasBlockOffset, markBlockOffset, writeBlockOffset} from "./cell-store-block";

/** Detached document loading captures directly into private block drafts. */
export class CellStoreBuilder<Value> {
  readonly #drafts: CellBlockDrafts<Value> = new Map();
  #finished = false;
  constructor(readonly codec?: CellBlockCodec<Value>) {}

  has(row: number, col: number): boolean {
    const block = this.#drafts.get(col)?.get(Math.floor(row / 64));
    return !!block && hasBlockOffset(block, row % 64);
  }

  add(row: number, col: number, value: Value | Immutable<Value>): void {
    if (this.#finished) throw new Error("Cell store builder is closed.");
    assertIndex(row); assertIndex(col);
    if (this.has(row, col)) throw new TypeError("Duplicate document cell coordinate.");
    const captured = ownData(value) as Immutable<Value>;
    writeBlockOffset(this.#block(row, col), row % 64, captured);
  }

  /** Only document decoders supply captures after complete field validation. */
  addCaptured(row: number, col: number, capture: GraphCapture<Value>): void {
    if (this.#finished) throw new Error("Cell store builder is closed.");
    assertIndex(row); assertIndex(col);
    if (this.has(row, col)) throw new TypeError("Duplicate document cell coordinate.");
    const block = this.#block(row, col);
    if (!block.payload?.writeCaptured) throw new Error("Cell codec cannot write validated captures.");
    block.payload.writeCaptured(row % 64, capture);
    markBlockOffset(block, row % 64);
  }

  #block(row: number, col: number) {
    let bands = this.#drafts.get(col);
    if (!bands) {bands = new Map(); this.#drafts.set(col, bands);}
    const band = Math.floor(row / 64);
    let block = bands.get(band);
    if (!block) {block = draftCellBlock(undefined, this.codec, true); bands.set(band, block);}
    return block;
  }

  planFinish(): Generator<void, CellStore<Value>, unknown> {
    if (this.#finished) throw new Error("Cell store builder is closed.");
    this.#finished = true;
    const drafts = this.#drafts, codec = this.codec;
    const plan = (function* () {
      // Account for occupied slots as well as blocks so bulk loading remains
      // cooperative even when its directory is much smaller than its contents.
      let work = 0;
      try {
        for (const bands of drafts.values()) for (const block of bands.values())
          for (let offset = 0; offset < 64; offset++) if (hasBlockOffset(block, offset) && ++work % 128 === 0) yield;
        return yield* planFinishCellBlocks<Value>(null, drafts, codec);
      } finally {drafts.clear();}
    })();
    // An unstarted generator does not enter its finally on return()/throw().
    // Cleanup must also cover cancellation before the first preparation step.
    const close = plan.return.bind(plan), fail = plan.throw.bind(plan);
    plan.return = value => {drafts.clear(); return close(value);};
    plan.throw = error => {drafts.clear(); return fail(error);};
    return plan;
  }
}
