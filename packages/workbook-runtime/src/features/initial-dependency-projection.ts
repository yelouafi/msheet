import {CellEditor, readStoredCell, readUnobservedStoredCell, type CellChange, type CellStore} from "../internal/cell-store";
import {CellStoreBuilder} from "../internal/cell-store-builder";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import {assertIndex} from "../internal/numeric-tree";
import type {Immutable} from "../internal/owned-data";
import type {CalculationDependencies} from "../model/calculation-dependencies";

export type DependencyProjectionEditor = Pick<CellEditor<CalculationDependencies>, "set" | "delete" | "planFinishProjection">;
const absent = readStoredCell<CalculationDependencies>(null, 0, 0);

export function createDependencyProjection(previous: CellStore<CalculationDependencies>): DependencyProjectionEditor {
  return previous === null ? new InitialDependencyProjection() : new CellEditor(previous, new PackedCellCodec<CalculationDependencies>());
}

/** A stable pass supplies each dirty coordinate once. Empty-base preparation
 * packs those final traces directly rather than retaining expanded effects. */
export class InitialDependencyProjection implements DependencyProjectionEditor {
  readonly #builder = new CellStoreBuilder(new PackedCellCodec<CalculationDependencies>());
  #coordinates: number[] = [];
  #closed = false;
  set(row: number, col: number, value: CalculationDependencies | Immutable<CalculationDependencies>): void {
    this.#check(row, col);
    this.#builder.add(row, col, value);
    this.#coordinates.push(row, col);
  }
  delete(row: number, col: number): void {
    this.#check(row, col);
    if (this.#builder.has(row, col)) throw Error("Initial dependency coordinates must be visited once.");
  }
  #check(row: number, col: number): void {
    if (this.#closed) throw Error("Initial dependency projection is closed.");
    assertIndex(row); assertIndex(col);
  }
  planFinishProjection(): ReturnType<CellEditor<CalculationDependencies>["planFinishProjection"]> {
    if (this.#closed) throw Error("Initial dependency projection is closed.");
    this.#closed = true;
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
