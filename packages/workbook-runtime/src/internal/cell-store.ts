import {packCellKey, isCellCoordinate, type CellKey} from "@msheet/core/cell-address";
import type {CellBlockCodec, CellBlockPayload} from "./cell-store-codec";
import { createOwnedArrayBuilder, ownData, type Immutable } from "./owned-data";
import { assertIndex, planChangeNumeric, findNumeric, numericEntriesInRange, type NumericChange, type NumericTree } from "./numeric-tree";

import {cellCodec, cellDirectory, createCellStoreRoot, type CellBlock, type CellStoreRoot} from "./cell-store-root";
import {consumeBlockPayload, blockFieldReader, blockSize, blockValue, deleteBlockOffset, draftCellBlock, hasBlockOffset, projectCellBlock, sealCellBlock, writeBlockOffset, type CellBlockDraft} from "./cell-store-block";
import type {CellFieldReader} from "./cell-field";
import {dataHasOnlyFields, readDataField} from "./cell-field";
import type {GraphFieldProjection} from "./packed-graph";

export type CellStore<Value> = CellStoreRoot<Value> | null;
export type CellBlockDrafts<Value> = Map<number, Map<number, CellBlockDraft<Value>>>;
export type CellPresence<Value> =
  | { readonly present: false }
  | { readonly present: true; readonly value: Immutable<Value> };
// Absence has no coordinate or value payload. Share its owned representation
// across reads and effects instead of capturing one object per empty cell.
const absent = ownData({present: false as const});
export interface CellChange<Value> {
  readonly row: number;
  readonly col: number;
  readonly before: CellPresence<Value>;
  readonly after: CellPresence<Value>;
}
interface PendingCellChange<Value> {
  readonly row: number;
  readonly col: number;
  readonly before: CellPresence<Value> | undefined;
  readonly after: CellPresence<Value>;
}

function storedBlock<Value>(cells: CellStore<Value>, row: number, col: number): Immutable<CellBlock<Value>> | undefined {
  assertIndex(row); assertIndex(col);
  const bands = findNumeric(cellDirectory(cells), col)?.value as NumericTree<CellBlock<Value>> | undefined;
  return bands ? findNumeric<CellBlock<Value>>(bands, Math.floor(row / 64))?.value : undefined;
}

/** Borrow a sealed payload slot for one synchronous owner operation. */
export function consumeStoredCellPayload<Value, Result>(cells: CellStore<Value>, row: number, col: number,
  consume: (payload: CellBlockPayload<Value>, slot: number) => Result): Result | undefined {
  const block = storedBlock(cells, row, col);
  return block && hasBlockOffset(block, row % 64) ? consumeBlockPayload(block, row % 64, consume) : undefined;
}

/** Presence-only lookup; packed payloads need not be decoded. */
export function hasStoredCell<Value>(cells: CellStore<Value>, row: number, col: number): boolean {
  const block = storedBlock(cells, row, col);
  return !!block && hasBlockOffset(block, row % 64);
}

export function readStoredCell<Value>(cells: CellStore<Value>, row: number, col: number): CellPresence<Value> {
  const block = storedBlock(cells, row, col);
  return block && hasBlockOffset(block, row % 64) ? {present: true, value: blockValue(block, row % 64)} : absent;
}

/** Private logical reads without populating packed graph
 * identity caches. Reference-backed payloads retain their owned references. */
export function readUnobservedStoredCell<Value>(cells: CellStore<Value>, row: number, col: number): CellPresence<Value> {
  const block = storedBlock(cells, row, col);
  return block && hasBlockOffset(block, row % 64) ? {present: true, value: blockValue(block, row % 64, false)} : absent;
}

/** Inspect scalar fields without expanding a packed record. */
export function readStoredCellFields<Value>(cells: CellStore<Value>, row: number, col: number): CellFieldReader | undefined {
  const block = storedBlock(cells, row, col);
  return block && hasBlockOffset(block, row % 64) ? blockFieldReader(block, row % 64) : undefined;
}

/** Storage order is unspecified; readers order logical coordinates when needed. */
export function* storedCells<Value>(cells: CellStore<Value>): Generator<readonly [number, number, Immutable<Value>]> {
  yield* storedCellsInRange(cells, 0, 0, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER);
}

/** Private logical scans without populating identity caches. */
export function* unobservedStoredCells<Value>(cells: CellStore<Value>): Generator<readonly [number, number, Immutable<Value>]> {
  yield* storedCellsInRange(cells, 0, 0, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER, undefined, false);
}

/** Compare the low radix digits used by the existing logical export order. */
export function compareRadixKeys(left: number, right: number): number {
  if (left === right) return 0;
  for (let place = 1; place <= 2 ** 52; place *= 16) {
    const difference = Math.floor(left / place) % 16 - Math.floor(right / place) % 16;
    if (difference) return difference;
  }
  return 0;
}

/** Preserve the document's existing row-then-column low-radix order without
 * rebuilding per-cell trees or sorting expanded cell triples. The lowest two
 * row digits select an offset and band residue; remaining digits order bands. */
export function* planOrderedStoredCells<Value>(cells: CellStore<Value>, remember = true): Generator<void, Iterable<readonly [number, number, Immutable<Value>]>> {
  type Band = {band: number; low: number; high: number; blocks: {col: number; block: Immutable<CellBlock<Value>>}[]};
  const bandsByKey = new Map<number, Band>(), groups: Band[][] = [[], [], [], []];
  let work = 0, transferred = false;
  try {
    // Column directory traversal already has the required low-radix order.
    for (const [col, bands] of numericEntriesInRange(cellDirectory(cells), 0, Number.MAX_SAFE_INTEGER))
      for (const [band, block] of numericEntriesInRange<CellBlock<Value>>(bands as NumericTree<CellBlock<Value>>, 0, Math.floor(Number.MAX_SAFE_INTEGER / 64))) {
        let group = bandsByKey.get(band);
        if (!group) {group = {band, low: 0, high: 0, blocks: []}; bandsByKey.set(band, group); groups[band % 4].push(group);}
        group.low |= block.low; group.high |= block.high; group.blocks.push({col, block});
        if (++work % 128 === 0) yield;
      }
    for (const group of groups) group.sort((a, b) => compareRadixKeys(Math.floor(a.band / 4), Math.floor(b.band / 4)));
    bandsByKey.clear(); transferred = true;
    return { *[Symbol.iterator]() {
      for (let firstDigit = 0; firstDigit < 16; firstDigit++) for (let secondDigit = 0; secondDigit < 16; secondDigit++) {
        const offset = firstDigit + (secondDigit % 4) * 16;
        for (const group of groups[Math.floor(secondDigit / 4)]) if (hasBlockOffset(group, offset)) {
          for (const {col, block} of group.blocks)
            if (hasBlockOffset(block, offset)) yield [group.band * 64 + offset, col, blockValue(block, offset, remember)] as const;
        }
      }
    }};
  } finally {
    bandsByKey.clear();
    if (!transferred) for (const group of groups) group.length = 0;
  }
}

/** Explicit logical comparison for a rebuilt projection, independently of root
 * identity or storage order. Generic editors themselves still use Object.is. */
export function equalStoredCells<Value>(left: CellStore<Value>, right: CellStore<Value>,
  equals: (left: Immutable<Value>, right: Immutable<Value>) => boolean): boolean {
  if (left === right) return true;
  let count = 0;
  for (const [row, col, value] of storedCells(left)) {
    const other = readStoredCell(right, row, col);
    if (!other.present || !equals(value, other.value)) return false;
    count++;
  }
  // Count blocks' occupied payloads without decoding the right-hand values.
  let otherCount = 0;
  for (const [, bands] of numericEntriesInRange(cellDirectory(right), 0, Number.MAX_SAFE_INTEGER))
    for (const [, block] of numericEntriesInRange<CellBlock<Value>>(bands as NumericTree<CellBlock<Value>>, 0, Math.floor(Number.MAX_SAFE_INTEGER / 64))) otherCount += blockSize(block);
  return count === otherCount;
}

/** Inclusive sparse rectangle traversal. Charges each directory node, selected
 * block and tested occupied slot; global coordinates never use bitwise packing. */
export function* storedCellsInRange<Value>(cells: CellStore<Value>, top: number, left: number, bottom: number, right: number, onVisit?: () => void, remember = true): Generator<readonly [number, number, Immutable<Value>]> {
  assertIndex(top); assertIndex(left); assertIndex(bottom); assertIndex(right);
  if (top > bottom || left > right) return;
  for (const [col, bands] of numericEntriesInRange(cellDirectory(cells), left, right, onVisit)) {
    for (const [band, block] of numericEntriesInRange<CellBlock<Value>>(bands as NumericTree<CellBlock<Value>>, Math.floor(top / 64), Math.floor(bottom / 64), onVisit)) {
      onVisit?.();
      const start = band * 64, first = Math.max(0, top - start), last = Math.min(63, bottom - start);
      for (let offset = first; offset <= last; offset++) if (hasBlockOffset(block, offset)) {
        onVisit?.(); yield [start + offset, col, blockValue(block, offset, remember)];
      }
    }
  }
}

/** Same rectangle/visit contract with private field readers in place of records. */
export function* storedCellFieldsInRange<Value>(cells: CellStore<Value>, top: number, left: number, bottom: number, right: number, onVisit?: () => void): Generator<readonly [number, number, CellFieldReader]> {
  assertIndex(top); assertIndex(left); assertIndex(bottom); assertIndex(right);
  if (top > bottom || left > right) return;
  for (const [col, bands] of numericEntriesInRange(cellDirectory(cells), left, right, onVisit)) {
    const firstBand = Math.floor(top / 64), lastBand = Math.floor(bottom / 64);
    // Point-sized layout windows need one band, not a range walk through its
    // radix siblings. Metered traversals retain their exact visit accounting.
    const single = firstBand === lastBand && !onVisit;
    const found = single ? findNumeric<CellBlock<Value>>(bands as NumericTree<CellBlock<Value>>, firstBand) : undefined;
    const blocks = single ? (found ? [[firstBand, found.value] as const] : [])
      : numericEntriesInRange<CellBlock<Value>>(bands as NumericTree<CellBlock<Value>>, firstBand, lastBand, onVisit);
    for (const [band, block] of blocks) {
      onVisit?.();
      const start = band * 64, first = Math.max(0, top - start), last = Math.min(63, bottom - start);
      for (let offset = first; offset <= last; offset++) if (hasBlockOffset(block, offset)) {
        onVisit?.(); yield [start + offset, col, blockFieldReader(block, offset)];
      }
    }
  }
}

/** Mask-only traversal for callers whose answer depends solely on coordinates. */
export function* storedCellCoordinatesInRange<Value>(cells: CellStore<Value>, top: number, left: number, bottom: number, right: number, onVisit?: () => void): Generator<readonly [number, number]> {
  assertIndex(top); assertIndex(left); assertIndex(bottom); assertIndex(right);
  if (top > bottom || left > right) return;
  for (const [col, bands] of numericEntriesInRange(cellDirectory(cells), left, right, onVisit)) {
    for (const [band, block] of numericEntriesInRange<CellBlock<Value>>(bands as NumericTree<CellBlock<Value>>, Math.floor(top / 64), Math.floor(bottom / 64), onVisit)) {
      onVisit?.();
      const start = band * 64, first = Math.max(0, top - start), last = Math.min(63, bottom - start);
      for (let offset = first; offset <= last; offset++) if (hasBlockOffset(block, offset)) {
        onVisit?.(); yield [start + offset, col];
      }
    }
  }
}

/** Cached full-store predicate traversal. Cache keys are immutable private
 * blocks, never decoded payloads or writable storage capabilities. */
export function* storedCellsMatching<Value>(cells: CellStore<Value>, matches: (value: Immutable<Value>) => boolean,
  cache: WeakMap<object, boolean>, onVisit?: () => void, matchesFields?: (read: CellFieldReader) => boolean): Generator<readonly [number, number]> {
  function match(block: Immutable<CellBlock<Value>>, offset: number): boolean {
    return matchesFields ? matchesFields(blockFieldReader(block, offset)) : matches(blockValue(block, offset));
  }
  function containsBlock(block: Immutable<CellBlock<Value>>): boolean {
    onVisit?.();
    const retained = cache.get(block); if (retained !== undefined) return retained;
    let result = false;
    for (let offset = 0; offset < 64; offset++) if (hasBlockOffset(block, offset)) {
      onVisit?.(); if (match(block, offset)) {result = true; break;}
    }
    cache.set(block, result); return result;
  }
  function contains(node: NumericTree<unknown>, outer: boolean): boolean {
    if (!node) return false;
    onVisit?.();
    const retained = cache.get(node); if (retained !== undefined) return retained;
    const result = node.kind === "branch" ? node.children.some(child => contains(child, outer))
      : outer ? contains(node.value as NumericTree<CellBlock<Value>>, false)
        : containsBlock(node.value as Immutable<CellBlock<Value>>);
    cache.set(node, result); return result;
  }
  function* visit(node: NumericTree<unknown>, outer: boolean, col = 0): Generator<readonly [number, number]> {
    if (!node || !contains(node, outer)) return;
    if (node.kind === "branch") {for (const child of node.children) yield* visit(child, outer, col);}
    else if (outer) yield* visit(node.value as NumericTree<CellBlock<Value>>, false, node.key);
    else {
      const block = node.value as Immutable<CellBlock<Value>>;
      for (let offset = 0; offset < 64; offset++) if (hasBlockOffset(block, offset)) {
        onVisit?.(); if (match(block, offset)) yield [node.key * 64 + offset, col];
      }
    }
  }
  yield* visit(cellDirectory(cells), true);
}

/** Map payloads without exposing directory topology or retaining effect maps. */
export function* planMapStoredCells<Value, Next>(cells: CellStore<Value>, map: (value: Immutable<Value>) => Next | Immutable<Next>, codec?: CellBlockCodec<Next>,
  projection?: {readonly fields: GraphFieldProjection; readonly accepts: (read: CellFieldReader) => boolean}): Generator<void, CellStore<Next>> {
  if (projection) return yield* planProjectStoredCells(cells, map, codec, {...projection, fields: ownData(projection.fields)});
  const drafts: CellBlockDrafts<Next> = new Map();
  let work = 0;
  try {
    for (const [row, col, value] of storedCells(cells)) {
      if (++work % 128 === 0) yield;
      let bands = drafts.get(col); if (!bands) {bands = new Map(); drafts.set(col, bands);}
      const band = Math.floor(row / 64);
      let draft = bands.get(band); if (!draft) {draft = draftCellBlock(undefined, codec, true); bands.set(band, draft);}
      writeBlockOffset(draft, row % 64, ownData(map(value)) as Immutable<Next>);
    }
    return yield* planFinishCellBlocks<Next>(null, drafts, codec);
  } finally {drafts.clear();}
}

function* planProjectStoredCells<Value, Next>(cells: CellStore<Value>, map: (value: Immutable<Value>) => Next | Immutable<Next>, codec: CellBlockCodec<Next> | undefined,
  projection: {readonly fields: GraphFieldProjection; readonly accepts: (read: CellFieldReader) => boolean}): Generator<void, CellStore<Next>> {
  const columns: NumericChange<NumericTree<CellBlock<Next>>>[] = [];
  let work = 0;
  try {
    for (const [col, bands] of numericEntriesInRange(cellDirectory(cells), 0, Number.MAX_SAFE_INTEGER)) {
      const changes: NumericChange<CellBlock<Next>>[] = [];
      for (const [band, block] of numericEntriesInRange<CellBlock<Value>>(bands as NumericTree<CellBlock<Value>>, 0, Number.MAX_SAFE_INTEGER)) {
        let accepted = true;
        for (let offset = 0; offset < 64; offset++) if (hasBlockOffset(block, offset)) {
          if (++work % 128 === 0) yield;
          if (!projection.accepts(blockFieldReader(block, offset))) accepted = false;
        }
        let projected = accepted ? projectCellBlock<Value, Next>(block, projection.fields) : undefined;
        if (!projected) {
          const draft = draftCellBlock<Next>(undefined, codec, true);
          for (let offset = 0; offset < 64; offset++) if (hasBlockOffset(block, offset)) {
            if (++work % 128 === 0) yield;
            writeBlockOffset(draft, offset, ownData(map(blockValue(block, offset))) as Immutable<Next>);
          }
          projected = sealCellBlock(draft, undefined, codec) ?? undefined;
        }
        if (projected) changes.push({key: band, present: true, value: projected});
      }
      columns.push({key: col, present: true, value: yield* planChangeNumeric<CellBlock<Next>>(null, changes)});
    }
    return createCellStoreRoot(yield* planChangeNumeric(null, columns), codec);
  } finally {columns.length = 0;}
}

/** Finalize only touched blocks and paths. Drafts are transferred from closed
 * builders/editors, and discarded even if a suspended plan is abandoned. */
export function* planFinishCellBlocks<Value>(base: CellStore<Value>, drafts: CellBlockDrafts<Value>, codec = cellCodec(base)): Generator<void, CellStore<Value>> {
  const directory = cellDirectory(base), columns: NumericChange<NumericTree<CellBlock<Value>>>[] = [];
  let work = 0;
  try {
    for (const [col, bands] of drafts) {
      const previous = (findNumeric(directory, col)?.value ?? null) as NumericTree<CellBlock<Value>>;
      const changes: NumericChange<CellBlock<Value>>[] = [];
      for (const [band, draft] of bands) {
        if (++work % 128 === 0) yield;
        const block = sealCellBlock(draft, findNumeric<CellBlock<Value>>(previous, band)?.value, codec);
        changes.push(block ? {key: band, present: true, value: block} : {key: band, present: false});
      }
      const next = yield* planChangeNumeric<CellBlock<Value>>(previous, changes);
      columns.push(next ? {key: col, present: true, value: next} : {key: col, present: false});
      bands.clear();
    }
    const next = yield* planChangeNumeric(directory, columns);
    return next === directory ? base : createCellStoreRoot(next, codec);
  } finally {drafts.clear();}
}

/**
 * A cell-only capability for one detached command. It has no access to other
 * stores, lifecycle methods, or the current workbook. Finish revokes writes and
 * returns net effects from actual storage edits, not a declared effect list.
 */
export class CellEditor<Value> {
  readonly #base: CellStore<Value>;
  readonly #codec?: CellBlockCodec<Value>;
  #finished = false;
  readonly #changes = new Map<CellKey, PendingCellChange<Value>>();

  constructor(base: CellStore<Value>, codec = cellCodec(base)) { this.#base = base; this.#codec = cellCodec(base) ?? codec; }

  read(row: number, col: number): CellPresence<Value> {
    assertIndex(row);
    assertIndex(col);
    const key = packCellKey(row, col), pending = this.#changes.get(key);
    if (!pending) return readStoredCell(this.#base, row, col);
    // A read owns the exposed presence record without sealing effects that may
    // still be superseded. Cache it privately to retain repeated-read identity.
    const after = ownData(pending.after) as CellPresence<Value>;
    if (after.present) this.#codec?.observe?.(after.value);
    if (after !== pending.after) this.#changes.set(key, {...pending, after});
    return after;
  }

  /** Snapshot of this editor's current fields. Captured pending values and
   * immutable base payloads stay exact when later edits replace this slot. */
  readFields(row: number, col: number): CellFieldReader | undefined {
    assertIndex(row); assertIndex(col);
    const pending = this.#changes.get(packCellKey(row, col));
    if (!pending) return readStoredCellFields(this.#base, row, col);
    if (!pending.after.present) return undefined;
    const value = pending.after.value;
    return Object.assign((path: readonly string[]) => readDataField(value, path),
      {hasOnly: (path: readonly string[], allowed: readonly string[], exact?: boolean) => dataHasOnlyFields(value, path, allowed, exact)});
  }

  /** Reuse scalar classification of immutable base slots during one calculation
   * pass. Pending writes always take precedence, including deletion and revert.
   * `null` means absent; `undefined` means present but not selected. */
  prepareFieldSelector<Result extends object>(select: (read: CellFieldReader) => Result | undefined):
    (row: number, col: number) => Result | null | undefined {
    const base = new Map<CellKey, Result | null | undefined>();
    return (row, col) => {
      assertIndex(row); assertIndex(col);
      const key = packCellKey(row, col), pending = this.#changes.get(key);
      if (pending) {
        if (!pending.after.present) return null;
        const value = pending.after.value;
        const read = Object.assign((path: readonly string[]) => readDataField(value, path),
          {hasOnly: (path: readonly string[], allowed: readonly string[], exact?: boolean) => dataHasOnlyFields(value, path, allowed, exact)});
        return select(read);
      }
      if (base.has(key)) return base.get(key);
      const read = readStoredCellFields(this.#base, row, col);
      const selected = read ? select(read) : null;
      if (base.size < 4096) base.set(key, selected);
      return selected;
    };
  }

  /** Discard only this coordinate's unpublished change, restoring the exact
   * immutable base. This cannot replace a store or publish workbook state. */
  revert(row: number, col: number): void {
    this.#check(row, col);
    this.#changes.delete(packCellKey(row, col));
  }

  set(row: number, col: number, value: Value | Immutable<Value>): void {
    this.#check(row, col);
    // Own before recording any work, including values used by effect consumers.
    const after = { present: true as const, value: ownData(value) as Immutable<Value> };
    this.#record(row, col, after);
  }

  delete(row: number, col: number): void {
    this.#check(row, col);
    const key = packCellKey(row, col);
    if (!hasStoredCell(this.#base, row, col)) this.#changes.delete(key);
    else this.#changes.set(key, {row, col, before: undefined, after: absent});
  }

  finish(): { readonly cells: CellStore<Value>; readonly changes: readonly CellChange<Value>[] } {
    const plan = this.planFinish();
    let step = plan.next();
    while (!step.done) step = plan.next();
    return step.value;
  }

  /** Revoke writes immediately, before the returned plan is started. The plan
   * retains only this editor's captured changes and never exposes partial trees. */
  planFinish(): Generator<void, { readonly cells: CellStore<Value>; readonly changes: readonly CellChange<Value>[] }, unknown> {
    return this.#planFinish(true);
  }

  /** Calculated projections need the immutable store without a retained effect log. */
  planFinishCells(): Generator<void, CellStore<Value>, unknown> {
    const plan = this.#planFinish(false);
    return (function* () {return (yield* plan).cells;})();
  }

  /** Private preparation can replay net effects without copying an owned effect
   * vector. Every payload was captured by set() or read from the immutable base;
   * wrapper records belong exclusively to this editor and are sealed on replay. */
  planFinishProjection(): Generator<void, {readonly cells: CellStore<Value>; readonly changes: Iterable<CellChange<Value>>; readonly changed: boolean}, unknown> {
    const plan = this.#planFinish(false), changes = this.#changes, changed = changes.size > 0, editor = this;
    return (function* () {
      const result = yield* plan;
      return {cells: result.cells, changed, changes: {
        *[Symbol.iterator]() {
          for (const pending of changes.values()) {
            const change = editor.#resolveBefore(pending);
            Object.freeze(change.before); Object.freeze(change.after);
            yield Object.freeze(change);
          }
        },
      }};
    })();
  }

  #planFinish(captureChanges: boolean): Generator<void, { readonly cells: CellStore<Value>; readonly changes: readonly CellChange<Value>[] }, unknown> {
    if (this.#finished) throw new Error("Cell editor is closed.");
    this.#finished = true;
    const base = this.#base, changes = this.#changes, codec = this.#codec, editor = this;
    return (function* () {
      let work = 0;
      const drafts: CellBlockDrafts<Value> = new Map();
      const captured = createOwnedArrayBuilder<CellChange<Value>>();
      try {
        for (const pending of changes.values()) {
          if (++work % 128 === 0) yield;
          const change = captureChanges ? editor.#resolveBefore(pending) : pending;
          if (captureChanges) {
            if (change.before?.present) codec?.observe?.(change.before.value);
            if (change.after.present) codec?.observe?.(change.after.value);
            captured.append(change as CellChange<Value>);
          }
          let bands = drafts.get(change.col); if (!bands) {bands = new Map(); drafts.set(change.col, bands);}
          const band = Math.floor(change.row / 64);
          let draft = bands.get(band);
          if (!draft) {
            const previous = findNumeric(cellDirectory(base), change.col)?.value as NumericTree<CellBlock<Value>> | undefined;
            draft = draftCellBlock(previous ? findNumeric<CellBlock<Value>>(previous, band)?.value : undefined, codec);
            bands.set(band, draft);
          }
          if (change.after.present) writeBlockOffset(draft, change.row % 64, change.after.value);
          else deleteBlockOffset(draft, change.row % 64);
        }
        return ownData({cells: yield* planFinishCellBlocks(base, drafts, codec), changes: captured.finish()}) as {
          readonly cells: CellStore<Value>; readonly changes: readonly CellChange<Value>[];
        };
      } finally {drafts.clear();}
    })();
  }

  #check(row: number, col: number): void {
    if (this.#finished) throw new Error("Cell editor is closed.");
    if (!isCellCoordinate(row, col)) throw new RangeError("Invalid cell coordinate.");
  }

  #resolveBefore(change: PendingCellChange<Value>): CellChange<Value> {
    if (change.before !== undefined) return change as CellChange<Value>;
    const resolved = {...change, before: readStoredCell(this.#base, change.row, change.col)};
    this.#changes.set(packCellKey(change.row, change.col), resolved);
    return resolved;
  }

  #record(row: number, col: number, after: CellPresence<Value>): void {
    const before = readStoredCell(this.#base, row, col);
    const key = packCellKey(row, col);
    if (before.present === after.present && (!before.present || (after.present && (this.#codec ? this.#codec.equals(before.value, after.value) : Object.is(before.value, after.value))))) {
      this.#changes.delete(key);
    // Values were captured by set(). Provisional effect records stay private
    // until read or finalization, so overwritten/deleted drafts need no deep copy.
    } else this.#changes.set(key, {row, col, before, after});
  }
}
