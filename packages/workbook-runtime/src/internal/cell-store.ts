import { createOwnedArrayBuilder, ownData, type Immutable } from "./owned-data";
import { assertIndex, changeNumeric, findNumeric, numericEntries, numericEntriesInRange, type NumericChange, type NumericTree } from "./numeric-tree";

export type CellStore<Value> = NumericTree<NumericTree<Value>>;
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

export function readStoredCell<Value>(cells: CellStore<Value>, row: number, col: number): CellPresence<Value> {
  assertIndex(row);
  assertIndex(col);
  const rows = findNumeric(cells, row);
  const cell = rows ? findNumeric<Value>(rows.value as NumericTree<Value>, col) : null;
  return cell ? { present: true, value: cell.value } : absent;
}

export function* storedCells<Value>(cells: CellStore<Value>): Generator<readonly [number, number, Immutable<Value>]> {
  for (const [row, columns] of numericEntries(cells)) {
    for (const [col, value] of numericEntries<Value>(columns as NumericTree<Value>)) yield [row, col, value];
  }
}

/** Inclusive sparse rectangle traversal; empty rectangles yield no cells. */
export function* storedCellsInRange<Value>(cells: CellStore<Value>, top: number, left: number, bottom: number, right: number, onVisit?: () => void): Generator<readonly [number, number, Immutable<Value>]> {
  assertIndex(top); assertIndex(left); assertIndex(bottom); assertIndex(right);
  if (top > bottom || left > right) return;
  for (const [row, columns] of numericEntriesInRange(cells, top, bottom, onVisit)) {
    for (const [col, value] of numericEntriesInRange<Value>(columns as NumericTree<Value>, left, right, onVisit)) yield [row, col, value];
  }
}

/**
 * A cell-only capability for one detached command. It has no access to other
 * stores, lifecycle methods, or the current workbook. Finish revokes writes and
 * returns net effects from actual storage edits, not a declared effect list.
 */
export class CellEditor<Value> {
  readonly #base: CellStore<Value>;
  #finished = false;
  readonly #changes = new Map<string, CellChange<Value>>();

  constructor(base: CellStore<Value>) { this.#base = base; }

  /** Read an owned payload without publishing a provisional presence wrapper.
   * Callers needing to distinguish an absent cell from a stored undefined use read(). */
  readValue(row: number, col: number): Immutable<Value> | undefined {
    assertIndex(row);
    assertIndex(col);
    const pending = this.#changes.get(`${row}:${col}`);
    const presence = pending?.after ?? readStoredCell(this.#base, row, col);
    return presence.present ? presence.value : undefined;
  }

  read(row: number, col: number): CellPresence<Value> {
    assertIndex(row);
    assertIndex(col);
    const key = `${row}:${col}`, pending = this.#changes.get(key);
    if (!pending) return readStoredCell(this.#base, row, col);
    // A read owns the exposed presence record without sealing effects that may
    // still be superseded. Cache it privately to retain repeated-read identity.
    const after = ownData(pending.after) as CellPresence<Value>;
    if (after !== pending.after) this.#changes.set(key, {...pending, after});
    return after;
  }

  set(row: number, col: number, value: Value | Immutable<Value>): void {
    this.#check(row, col);
    // Own before recording any work, including values used by effect consumers.
    const after = { present: true as const, value: ownData(value) as Immutable<Value> };
    this.#record(row, col, after);
  }

  delete(row: number, col: number): void {
    this.#check(row, col);
    this.#record(row, col, absent);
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
    const plan = this.#planFinish(false), changes = this.#changes, changed = changes.size > 0;
    return (function* () {
      const result = yield* plan;
      return {cells: result.cells, changed, changes: {
        *[Symbol.iterator]() {
          for (const change of changes.values()) {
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
    const base = this.#base, changes = this.#changes;
    return (function* () {
      let work = 0;
      const byRow = new Map<number, NumericChange<Value>[]>();
      const captured = createOwnedArrayBuilder<CellChange<Value>>();
      for (const pending of changes.values()) {
        if (++work % 128 === 0) yield;
        const change = pending;
        if (captureChanges) captured.append(change);
        let row = byRow.get(change.row);
        if (!row) { row = []; byRow.set(change.row, row); }
        row.push(change.after.present
          ? { key: change.col, present: true, value: change.after.value }
          : { key: change.col, present: false });
      }
      const rows: NumericChange<NumericTree<Value>>[] = [];
      for (const [row, changes] of byRow) {
        if (++work % 128 === 0) yield;
        const previous = findNumeric(base, row)?.value ?? null;
        const columns = changeNumeric<Value>(previous as NumericTree<Value>, changes);
        rows.push(columns ? { key: row, present: true, value: columns } : { key: row, present: false });
      }
      return ownData({
        cells: changeNumeric(base, rows),
        changes: captured.finish(),
      }) as { readonly cells: CellStore<Value>; readonly changes: readonly CellChange<Value>[] };
    })();
  }

  #check(row: number, col: number): void {
    if (this.#finished) throw new Error("Cell editor is closed.");
    assertIndex(row);
    assertIndex(col);
  }

  #record(row: number, col: number, after: CellPresence<Value>): void {
    const before = readStoredCell(this.#base, row, col);
    const key = `${row}:${col}`;
    if (before.present === after.present && (!before.present || (after.present && Object.is(before.value, after.value)))) {
      this.#changes.delete(key);
    // Values were captured by set(). Provisional effect records stay private
    // until read or finalization, so overwritten/deleted drafts need no deep copy.
    } else this.#changes.set(key, {row, col, before, after});
  }
}
