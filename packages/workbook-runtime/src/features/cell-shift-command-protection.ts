import type { CellShift } from "../internal/cell-shift";
import type { Immutable } from "../internal/owned-data";
import type { AuthoredSheet } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import { checkEditableRangeProtection } from "./editable-range-protection";

/** Permission comes from the original sheet. A projected editable range cannot
 * authorize the edit that moved it, and password ranges remain locked. */
export function checkCellShiftCommandProtection(sheet: Immutable<AuthoredSheet>, shift: CellShift, budget: CalculationBudget) {
  const other = shift.axis === "row" ? "col" : "row";
  const band = {start: {row: 0, col: 0}, end: {row: 0, col: 0}};
  band.start[shift.axis] = shift.index; band.end[shift.axis] = shift.index + shift.count - 1;
  band.start[other] = shift.orthogonalStart; band.end[other] = shift.orthogonalEnd;
  if (shift.kind === "delete") {
    // Cell deletion shifts every later cell in this lane, including blanks.
    // Whole-row/column deletion permissions do not grant cell-edit access.
    band.end[shift.axis] = (shift.axis === "row" ? sheet.gridRows : sheet.gridCols) - 1;
    return checkEditableRangeProtection(sheet, band, budget);
  }
  // Local insertion moves existing cells without granting edit access or
  // changing worksheet axes. It retains the legacy insertion policy; occupied
  // edge overflow and every displaced owner are validated by preparation.
  return undefined;
}
