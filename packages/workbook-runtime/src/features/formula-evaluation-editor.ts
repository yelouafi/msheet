import type {CellStore} from "../internal/cell-store";
import {assertIndex, changeNumeric, findNumeric, setNumeric, type NumericChange, type NumericTree} from "../internal/numeric-tree";
import {ownData, type Immutable} from "../internal/owned-data";
import type {FormulaEvaluationInput} from "../model/workbook";

/** All evaluations in an ordinary command use one captured input. Keep only
 * coordinates, and share identical single-column rows when publishing stamps.
 * Replay uses CellEditor because its inputs can differ for every formula. */
export class FormulaEvaluationEditor {
  readonly #base: CellStore<FormulaEvaluationInput>;
  readonly #evaluation: Immutable<FormulaEvaluationInput>;
  readonly #rows = new Map<number, Map<number, boolean>>();
  #finished = false;
  constructor(base: CellStore<FormulaEvaluationInput>, evaluation: Immutable<FormulaEvaluationInput>) {
    this.#base = base; this.#evaluation = ownData(evaluation);
  }
  set(row: number, col: number, evaluation: Immutable<FormulaEvaluationInput>): void {
    if (evaluation !== this.#evaluation) throw Error("Formula evaluation editor requires one captured input.");
    this.#record(row, col, true);
  }
  delete(row: number, col: number): void { this.#record(row, col, false); }
  #record(row: number, col: number, present: boolean): void {
    if (this.#finished) throw Error("Formula evaluation editor is closed.");
    assertIndex(row); assertIndex(col);
    let columns = this.#rows.get(row);
    if (!columns) {columns = new Map(); this.#rows.set(row, columns);}
    columns.set(col, present);
  }
  planFinishCells(): Generator<void, CellStore<FormulaEvaluationInput>> {
    if (this.#finished) throw Error("Formula evaluation editor is closed.");
    this.#finished = true;
    const base = this.#base, rows = this.#rows, evaluation = this.#evaluation;
    return (function* () {
      let work = 0;
      const replacements: NumericChange<NumericTree<FormulaEvaluationInput>>[] = [];
      const singleColumns = new Map<number, NumericTree<FormulaEvaluationInput>>();
      for (const [row, writes] of rows) {
        if (++work % 128 === 0) yield;
        const previous = findNumeric(base, row)?.value as NumericTree<FormulaEvaluationInput> | undefined;
        let columns: NumericTree<FormulaEvaluationInput>;
        const first = writes.entries().next().value!;
        if (writes.size === 1 && first[1] && (!previous || previous.kind === "leaf" && previous.key === first[0])) {
          const col = first[0];
          if (previous?.kind === "leaf" && previous.value === evaluation) columns = previous;
          else {
            columns = singleColumns.get(col) ?? setNumeric<FormulaEvaluationInput>(null, col, evaluation);
            singleColumns.set(col, columns);
          }
        } else {
          const changes: NumericChange<FormulaEvaluationInput>[] = [];
          for (const [key, present] of writes) {
            if (++work % 128 === 0) yield;
            changes.push(present ? {key, present, value: evaluation} : {key, present});
          }
          columns = changeNumeric(previous ?? null, changes);
        }
        if (columns === (previous ?? null)) continue;
        replacements.push(columns ? {key: row, present: true, value: columns} : {key: row, present: false});
      }
      return changeNumeric(base, replacements);
    })();
  }
}
