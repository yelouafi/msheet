import {PackedCellCodec} from "../internal/packed-cell-codec";
import {CellEditor, storedCellsInRange, type CellStore} from "../internal/cell-store";
import type {AxisSplice} from "../internal/axis-splice";
import type {AuthoredCell} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";

/** The projected axis base equals p-1's base. Copy its format-bearing records
 * verbatim, including explicit defaults, without inheriting any authored content
 * or metadata. The original sealed store remains the sole donor. */
export function* planStructuralInsertedFormats(original: CellStore<AuthoredCell>, moved: CellStore<AuthoredCell>,
  axis: "row" | "col", splice: AxisSplice, crossSize: number, budget: CalculationBudget) {
  const source = splice.index - 1;
  const donors: {row: number; col: number; format: NonNullable<AuthoredCell["format"]>}[] = [];
  for (const [row, col, cell] of storedCellsInRange(original,
    axis === "row" ? source : 0, axis === "col" ? source : 0,
    axis === "row" ? source : crossSize - 1, axis === "col" ? source : crossSize - 1)) {
    budget.charge("maxCellReads", 1);
    if (cell.format !== undefined) donors.push({row, col, format: cell.format});
  }
  const end = Math.min(splice.index + splice.count, splice.size);
  // Reject the entire expansion before allocating any destination records.
  budget.charge("maxMaterializedCells", donors.length * (end - splice.index));
  const editor = new CellEditor<AuthoredCell>(moved, new PackedCellCodec<AuthoredCell>());
  let work = 0;
  for (const donor of donors) for (let index = splice.index; index < end; index++) {
    if (++work % 128 === 0) yield;
    editor.set(axis === "row" ? index : donor.row, axis === "col" ? index : donor.col,
      {content: {kind: "literal", input: "", value: null}, format: donor.format});
  }
  return yield* editor.planFinish();
}
