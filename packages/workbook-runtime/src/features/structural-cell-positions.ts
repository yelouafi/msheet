import {PackedCellCodec} from "../internal/packed-cell-codec";
import { CellEditor, storedCells, type CellStore } from "../internal/cell-store";
import type { AxisSplice } from "../internal/axis-splice";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

/** Relocate authored records from a sealed source. Formula references require
 * a separate workbook-wide structural rewrite, never copy-style translation.
 * The root must compose that rewrite and every metadata owner before publishing. */
export function* planStructuralCellPositions(cells: CellStore<AuthoredCell>, axis: "row" | "col",
  splice: AxisSplice, budget: CalculationBudget) {
  if (axis !== "row" && axis !== "col") throw new TypeError("Invalid worksheet axis.");
  let work = 0;
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>());
  // Clear first, then populate from the original store; shifting across occupied
  // destinations must not destroy source records or resurrect removed records.
  for (const [row, col] of storedCells(cells)) {
    if (++work % 128 === 0) yield;
    budget.charge("maxCellReads", 1);
    const source = axis === "row" ? row : col, destination = splice.mapIndex(source);
    if (destination === source) continue;
    if (destination === null && splice.kind === "insert")
      throw new TypeError("Inserting rows/columns would discard existing cells at the end of the sheet.");
    budget.charge("maxMaterializedCells", 1);
    editor.delete(row, col);
  }
  for (const [row, col, cell] of storedCells(cells)) {
    if (++work % 128 === 0) yield;
    budget.charge("maxCellReads", 1);
    const source = axis === "row" ? row : col, destination = splice.mapIndex(source);
    if (destination === null || destination === source) continue;
    budget.charge("maxMaterializedCells", 1);
    editor.set(axis === "row" ? destination : row, axis === "col" ? destination : col, cell);
  }
  return yield* editor.planFinish();
}

export function prepareStructuralCellPositions(...args: Parameters<typeof planStructuralCellPositions>) {
  const plan = planStructuralCellPositions(...args);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}
