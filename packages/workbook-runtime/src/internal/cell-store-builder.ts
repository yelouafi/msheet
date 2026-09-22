import {ownData, type Immutable} from "./owned-data";
import {assertIndex, changeNumeric, type NumericChange, type NumericTree} from "./numeric-tree";
import type {CellStore} from "./cell-store";

/** Detached document loading needs a store, not mutation/history effects. */
export class CellStoreBuilder<Value> {
  readonly #rows = new Map<number, Map<number, Immutable<Value>>>();
  #finished = false;

  has(row: number, col: number): boolean {
    return this.#rows.get(row)?.has(col) ?? false;
  }

  add(row: number, col: number, value: Value | Immutable<Value>): void {
    if (this.#finished) throw new Error("Cell store builder is closed.");
    assertIndex(row); assertIndex(col);
    if (this.has(row, col)) throw new TypeError("Duplicate document cell coordinate.");
    const captured = ownData(value) as Immutable<Value>;
    let columns = this.#rows.get(row);
    if (!columns) {columns = new Map(); this.#rows.set(row, columns);}
    columns.set(col, captured);
  }

  planFinish(): Generator<void, CellStore<Value>, unknown> {
    if (this.#finished) throw new Error("Cell store builder is closed.");
    this.#finished = true;
    const source = this.#rows;
    return (function* () {
      const rows: NumericChange<NumericTree<Value>>[] = [];
      let work = 0;
      try {
        for (const [row, columns] of source) {
          const changes: NumericChange<Value>[] = [];
          for (const [col, value] of columns) {
            if (++work % 128 === 0) yield;
            changes.push({key: col, present: true, value});
          }
          rows.push({key: row, present: true, value: changeNumeric<Value>(null, changes)});
        }
        return changeNumeric<NumericTree<Value>>(null, rows);
      } finally {source.clear();}
    })();
  }
}

