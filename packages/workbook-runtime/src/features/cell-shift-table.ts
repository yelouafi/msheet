import type { AuthoredTable } from "../model/workbook";
import type { CellShift } from "../internal/cell-shift";
import { cellShiftAxisProjection } from "../internal/cell-shift-axis-projection";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { projectCellShiftOwner } from "./cell-shift-sheet-geometry";
import { prepareStructuralTable } from "./structural-table";

/** Reuse table-axis semantics only after proving this complete owner fits the
 * lane. No sheet dimensions or owners outside that lane are projected here. */
export function prepareCellShiftTable(table: Immutable<AuthoredTable>, shift: CellShift,
  additions: readonly {readonly id: string; readonly name?: string}[], budget: CalculationBudget, droppedBodies?: {top: number; bottom: number}[]) {
  if (!shift.affects(table.range)) {
    if (additions.length) throw new TypeError("An unaffected table cannot acquire inserted columns.");
    return ownData({table, addedColumns: [], removedColumns: []});
  }
  projectCellShiftOwner(table.range, shift);
  return prepareStructuralTable(table, shift.axis, cellShiftAxisProjection(shift), additions, budget, false, droppedBodies);
}
