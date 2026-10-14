import {UniformCellCodec} from "../internal/uniform-cell-codec";
import {CellEditor, type CellStore} from "../internal/cell-store";
import {ownData, type Immutable} from "../internal/owned-data";
import type {FormulaEvaluationInput} from "../model/workbook";

/** Ordinary evaluations share one owned capture across compact blocks. Replay
 * uses an ordinary editor because each formula can have a different input. */
export class FormulaEvaluationEditor {
  readonly #editor: CellEditor<FormulaEvaluationInput>;
  readonly #evaluation: Immutable<FormulaEvaluationInput>;
  constructor(base: CellStore<FormulaEvaluationInput>, evaluation: Immutable<FormulaEvaluationInput>) {
    this.#editor = new CellEditor(base, new UniformCellCodec<FormulaEvaluationInput>()); this.#evaluation = ownData(evaluation);
  }
  set(row: number, col: number, evaluation: Immutable<FormulaEvaluationInput>): void {
    if (evaluation !== this.#evaluation) throw Error("Formula evaluation editor requires one captured input.");
    this.#editor.set(row, col, evaluation);
  }
  delete(row: number, col: number): void {this.#editor.delete(row, col);}
  planFinishCells(): Generator<void, CellStore<FormulaEvaluationInput>> {return this.#editor.planFinishCells();}
}
