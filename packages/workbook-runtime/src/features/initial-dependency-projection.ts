import type {InitialReadIndexBuilder} from "../internal/read-index";
import {captureDependencyBatch, captureDependencies} from "../internal/dependency-trace";
import {CellEditor, readStoredCell, readUnobservedStoredCell, type CellChange, type CellStore} from "../internal/cell-store";
import {CellStoreBuilder} from "../internal/cell-store-builder";
import {DependencyCellCodec} from "../internal/dependency-cell-codec";
import {assertIndex} from "../internal/numeric-tree";
import {ownData, type Immutable} from "../internal/owned-data";
import type {CalculationDependencies} from "../model/calculation-dependencies";

export type DependencyProjectionEditor = Pick<CellEditor<CalculationDependencies>, "set" | "delete" | "planFinishProjection">;
const absent = readStoredCell<CalculationDependencies>(null, 0, 0);

export function createDependencyProjection(previous: CellStore<CalculationDependencies>, sheetId = "", index?: InitialReadIndexBuilder): DependencyProjectionEditor {
  return previous === null && index ? new InitialDependencyProjection(sheetId, index) : new CellEditor(previous, new DependencyCellCodec());
}

/** A stable pass supplies each dirty coordinate once. Empty-base preparation
 * packs those final traces directly rather than retaining expanded effects. */
export class InitialDependencyProjection implements DependencyProjectionEditor {
  readonly #builder = new CellStoreBuilder(new DependencyCellCodec());
  #coordinates: number[] = [];
  #closed = false;
  readonly #pending: {row: number; col: number; reads: Immutable<CalculationDependencies>; owner: {sheetId: string; row: number; col: number}}[] = [];
  #pendingReads = 0;
  constructor(readonly sheetId = "", readonly index?: InitialReadIndexBuilder) {}
  #flush(): void {
    const tokens = this.index ? captureDependencyBatch(this.#pending)
      : this.#pending.map(({reads, owner}) => captureDependencies(reads, owner));
    for (let slot = 0; slot < this.#pending.length; slot++) {
      const {row, col, reads} = this.#pending[slot];
      this.#builder.add(row, col, reads); this.index?.addTrace(tokens[slot]);
    }
    this.#pending.length = 0; this.#pendingReads = 0;
  }
  set(row: number, col: number, value: CalculationDependencies | Immutable<CalculationDependencies>): void {
    this.#check(row, col);
    if (this.#has(row, col)) throw TypeError("Duplicate document cell coordinate.");
    // A logical source may be reused at several coordinates. Give each owner
    // its own association while retaining the already-owned field arrays.
    const reads = ownData({...value}) as Immutable<CalculationDependencies>;
    this.#pending.push({row, col, reads, owner: {sheetId: this.sheetId, row, col}});
    this.#pendingReads += reads.values.length + reads.inputs.length + reads.occupancy.length;
    if (this.#pendingReads >= 256 || this.#pending.length === 256) this.#flush();
    this.#coordinates.push(row, col);
  }
  delete(row: number, col: number): void {
    this.#check(row, col);
    if (this.#has(row, col)) throw Error("Initial dependency coordinates must be visited once.");
  }
  discard(): void {
    if (this.#closed) return;
    this.#closed = true; this.#pending.length = 0; this.#coordinates.length = 0;
    this.#builder.planFinish().return(null);
  }
  #has(row: number, col: number): boolean {return this.#builder.has(row, col) || this.#pending.some(value => value.row === row && value.col === col);}
  #check(row: number, col: number): void {
    if (this.#closed) throw Error("Initial dependency projection is closed.");
    assertIndex(row); assertIndex(col);
  }
  planFinishProjection(): ReturnType<CellEditor<CalculationDependencies>["planFinishProjection"]> {
    if (this.#closed) throw Error("Initial dependency projection is closed.");
    this.#closed = true; this.#flush();
    const coordinates = this.#coordinates;
    this.#coordinates = [];
    return planInitialProjection(this.#builder.planFinish(), coordinates);
  }
}

// This factory captures only sealed storage and private, transferred coordinate
// backing. Neither the builder nor its finalization frame escapes through replay.
function initialChanges(cells: CellStore<CalculationDependencies>, coordinates: readonly number[]): Iterable<CellChange<CalculationDependencies>> {
  return {*[Symbol.iterator]() {
    for (let index = 0; index < coordinates.length; index += 2) {
      const row = coordinates[index], col = coordinates[index + 1], after = readUnobservedStoredCell(cells, row, col);
      if (!after.present) throw Error("Missing initial dependency trace.");
      yield Object.freeze({row, col, before: absent, after: Object.freeze(after)});
    }
  }};
}

function planInitialProjection(plan: Generator<void, CellStore<CalculationDependencies>, unknown>, coordinates: number[]):
  ReturnType<CellEditor<CalculationDependencies>["planFinishProjection"]> {
  let transferred = false;
  const result = (function* () {
    try {
      const cells = yield* plan;
      const changes = initialChanges(cells, Object.freeze(coordinates));
      transferred = true;
      return {cells, changes, changed: coordinates.length > 0};
    } finally {if (!transferred) coordinates.length = 0;}
  })();
  // An unstarted generator does not enter finally on return()/throw().
  const close = result.return.bind(result), fail = result.throw.bind(result);
  result.return = value => {if (!transferred) coordinates.length = 0; plan.return(null); return close(value);};
  result.throw = error => {if (!transferred) coordinates.length = 0; plan.return(null); return fail(error);};
  return result;
}
