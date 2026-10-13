import {PackedCellCodec} from "../internal/packed-cell-codec";
import { CellEditor, storedCells, type CellStore } from "../internal/cell-store";
import type { CellShift } from "../internal/cell-shift";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

/** Private participant only. All other owners and workbook-wide references must
 * be projected and validated before a command may publish these records. */
export function prepareCellShiftPositions(cells: CellStore<AuthoredCell>, shift: CellShift, budget: CalculationBudget) {
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>());
  for (const [row, col] of storedCells(cells)) {
    budget.charge("maxCellReads", 1);
    const next = shift.mapCoordinate({row, col});
    if (next?.row === row && next.col === col) continue;
    if (next === null && shift.kind === "insert") throw new TypeError("Cell insertion would discard an authored cell.");
    budget.charge("maxMaterializedCells", 1);
    editor.delete(row, col);
  }
  // Read from the retained source after every destination has been cleared.
  for (const [row, col, cell] of storedCells(cells)) {
    budget.charge("maxCellReads", 1);
    const next = shift.mapCoordinate({row, col});
    if (next === null || (next.row === row && next.col === col)) continue;
    budget.charge("maxMaterializedCells", 1);
    editor.set(next.row, next.col, cell);
  }
  return editor.finish();
}
