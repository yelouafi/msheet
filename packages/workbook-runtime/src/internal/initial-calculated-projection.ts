import {ownData, type Immutable} from "./owned-data";
import {assertIndex, findNumeric, type NumericTree} from "./numeric-tree";
import {cellDirectory, type CellBlock} from "./cell-store-root";
import {blockValue, deleteBlockOffset, hasBlockOffset, markBlockOffset, writeBlockOffset, type CellBlockDraft} from "./cell-store-block";
import {hasStoredCell, planFinishCellBlocks, readUnobservedStoredCell, readStoredCellFields, type CellBlockDrafts, type CellEditor, type CellPresence, type CellStore} from "./cell-store";
import {PackedCellCodec} from "./packed-cell-codec";
import type {CellValue} from "@msheet/core/types";
import {restoreValue} from "../model/value";
import type {DocumentValueFields} from "../model/document-value";
import {captureDocumentScalar, capturedScalarFields} from "./document-cell-captures";
import {calculatedScalarFields, equalScalarFields, scalarDomainValue} from "./calculated-scalar-fields";
import type {CalculatedCell} from "../model/workbook";

export type CalculatedProjection = Pick<CellEditor<CalculatedCell>, "read" | "set" | "delete" | "planFinishCells">;

/** Private result preparation over an immutable literal seed. Unlike a public
 * CellEditor it owns no effect log or closed-read identity contract. Each pass
 * gets independent drafts; only the last 128 logical reads are retained. */
export class InitialCalculatedProjection {
  readonly #drafts: CellBlockDrafts<CalculatedCell> = new Map();
  readonly #reads = new Map<string, CellPresence<CalculatedCell>>();
  readonly #codec = new PackedCellCodec<CalculatedCell>();
  #closed = false;
  constructor(readonly base: CellStore<CalculatedCell>) {}

  read(row: number, col: number): CellPresence<CalculatedCell> {
    this.#check(row, col);
    const key = `${row}:${col}`, cached = this.#reads.get(key);
    if (cached) {this.#reads.delete(key); this.#reads.set(key, cached); return cached;}
    const draft = this.#drafts.get(col)?.get(Math.floor(row / 64));
    const value = draft ? hasBlockOffset(draft, row % 64)
      ? {present: true as const, value: this.#payload(draft).read(row % 64)} : {present: false as const}
      : readUnobservedStoredCell(this.base, row, col);
    if (this.#reads.size === 128) this.#reads.delete(this.#reads.keys().next().value!);
    this.#reads.set(key, value);
    return value;
  }

  /** Detached evaluator values without materializing a calculated record. */
  readScalar(row: number, col: number): CellValue {
    this.#check(row, col);
    const draft = this.#drafts.get(col)?.get(Math.floor(row / 64));
    let fields: DocumentValueFields | undefined;
    if (draft) {
      if (!hasBlockOffset(draft, row % 64)) return null;
      fields = capturedScalarFields(this.#payload(draft).capture(row % 64)!);
    } else {
      const read = readStoredCellFields(this.base, row, col);
      if (!read) return null;
      fields = calculatedScalarFields(read);
    }
    if (fields) return scalarDomainValue(fields);
    const cell = this.read(row, col);
    return cell.present ? restoreValue(cell.value.value) : null;
  }

  /** Fields were validated at the same formula boundary as ordinary writes.
   * Sealing compares against the seed, preserving exact block/root no-ops. */
  setScalar(row: number, col: number, fields: DocumentValueFields): void {
    this.#check(row, col);
    const draft = this.#draft(row, col);
    markBlockOffset(draft, row % 64);
    const original = readStoredCellFields(this.base, row, col), previous = original && calculatedScalarFields(original);
    if (previous && equalScalarFields(previous, fields)) {
      const cell = readUnobservedStoredCell(this.base, row, col);
      if (cell.present) this.#payload(draft).write(row % 64, cell.value);
    } else this.#payload(draft).writeCaptured!(row % 64, captureDocumentScalar(fields));
    this.#reads.delete(`${row}:${col}`);
  }

  set(row: number, col: number, value: CalculatedCell | Immutable<CalculatedCell>): void {
    this.#check(row, col);
    const captured = ownData(value);
    if (this.#has(row, col)) {
      const current = this.read(row, col);
      if (current.present && this.#codec.equals(current.value, captured)) return;
    }
    writeBlockOffset(this.#draft(row, col), row % 64, captured);
    this.#reads.delete(`${row}:${col}`);
  }

  delete(row: number, col: number): void {
    this.#check(row, col);
    const draft = this.#drafts.get(col)?.get(Math.floor(row / 64));
    if (!this.#has(row, col)) return;
    deleteBlockOffset(draft ?? this.#draft(row, col), row % 64);
    this.#reads.delete(`${row}:${col}`);
  }

  /** Cancellation and discarded passes cannot retain their captured payloads. */
  discard(): void {this.#closed = true; this.#drafts.clear(); this.#reads.clear();}

  planFinishCells(): Generator<void, CellStore<CalculatedCell>> {
    if (this.#closed) throw Error("Initial calculated projection is closed.");
    this.#closed = true;
    this.#reads.clear();
    const drafts = this.#drafts, base = this.base, codec = this.#codec;
    const plan = (function* () {
      let work = 0;
      try {
        for (const [col, bands] of drafts) for (const [band, draft] of bands) {
          const previous = draft.base;
          // A provisional result can return to its literal seed. Preserve its
          // exact persistent block just as the ordinary editor does for no-ops.
          if (previous && previous.low === draft.low && previous.high === draft.high) {
            let unchanged = true;
            const payload = draft.payload as ReturnType<PackedCellCodec<CalculatedCell>["createProjectionDraft"]>;
            for (let offset = 0; offset < 64; offset++) if (hasBlockOffset(draft, offset)) {
              if (++work % 128 === 0) yield;
              if (!codec.equals(blockValue(previous, offset, false), payload.read(offset))) {unchanged = false; break;}
            }
            if (unchanged) {bands.delete(band); continue;}
          }
          for (let offset = 0; offset < 64; offset++) if (hasBlockOffset(draft, offset) && ++work % 128 === 0) yield;
          if (!bands.size) drafts.delete(col);
        }
        return yield* planFinishCellBlocks(base, drafts, codec);
      } finally {drafts.clear();}
    })();
    const close = plan.return.bind(plan), fail = plan.throw.bind(plan);
    plan.return = value => {drafts.clear(); return close(value);};
    plan.throw = error => {drafts.clear(); return fail(error);};
    return plan;
  }

  #payload(draft: CellBlockDraft<CalculatedCell>) {
    return draft.payload as ReturnType<PackedCellCodec<CalculatedCell>["createProjectionDraft"]>;
  }

  #has(row: number, col: number): boolean {
    const draft = this.#drafts.get(col)?.get(Math.floor(row / 64));
    return draft ? hasBlockOffset(draft, row % 64) : hasStoredCell(this.base, row, col);
  }

  #draft(row: number, col: number): CellBlockDraft<CalculatedCell> {
    let bands = this.#drafts.get(col);
    if (!bands) {bands = new Map(); this.#drafts.set(col, bands);}
    const band = Math.floor(row / 64);
    let draft = bands.get(band);
    if (!draft) {
      const previousBands = findNumeric(cellDirectory(this.base), col)?.value as NumericTree<CellBlock<CalculatedCell>> | undefined;
      const previous = previousBands ? findNumeric<CellBlock<CalculatedCell>>(previousBands, band)?.value : undefined;
      draft = {low: 0, high: 0, slots: [], base: previous, payload: this.#codec.createProjectionDraft()};
      if (previous) for (let offset = 0; offset < 64; offset++) if (hasBlockOffset(previous, offset))
        writeBlockOffset(draft, offset, blockValue(previous, offset, false));
      bands.set(band, draft);
    }
    return draft;
  }

  #check(row: number, col: number): void {
    if (this.#closed) throw Error("Initial calculated projection is closed.");
    assertIndex(row); assertIndex(col);
  }
}
