import type {SelectionRange} from "@msheet/core/types";
import type {CellShift} from "../internal/cell-shift";

/** A rectangular reference cannot encode surviving members across a partial
 * deletion lane. Reject before a bounding rectangle can widen its membership. */
export function validateCellShiftRectangularReference(range: SelectionRange, shift: CellShift): void {
  if (shift.kind === "delete" && shift.affects(range) && shift.laneRelation(range) === "partial")
    throw new TypeError("Cell deletion would split a rectangular reference.");
}
