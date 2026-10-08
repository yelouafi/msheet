import type { AuthoredSheet } from "./model/workbook";
import type { Immutable } from "./internal/owned-data";
import { ownData } from "./internal/owned-data";
import type { CellShift } from "./internal/cell-shift";
import type { CalculationBudget } from "./model/calculation-limits";
import { prepareCellShiftPositions } from "./features/cell-shift-positions";
import { prepareCellShiftSheetGeometry } from "./features/cell-shift-sheet-geometry";

/** Private local stage. Workbook-wide references, rules and structured owners
 * must still settle before this can become a publication candidate. */
export function prepareCellShiftSheetBase(sheet: Immutable<AuthoredSheet>, shift: CellShift, budget: CalculationBudget) {
  const geometry = prepareCellShiftSheetGeometry(sheet, shift, budget);
  const moved = prepareCellShiftPositions(sheet.cells, shift, budget);
  return {sheet: moved.cells === geometry.cells ? geometry : ownData({...geometry, cells: moved.cells}), changes: moved.changes};
}
