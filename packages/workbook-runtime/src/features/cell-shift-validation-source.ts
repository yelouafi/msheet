import {MAX_ROWS, MAX_COLS, spansWholeAxis} from "@msheet/core/cell-address";
import type {CellRange} from "@msheet/core/types";
import {CellShift} from "../internal/cell-shift";
import type {Immutable} from "../internal/owned-data";
import {validateCellShiftRectangularReference} from "./cell-shift-rectangular-reference";

/** Whole list sources ignore partial cell shifts. Finite references follow
 * worksheet coordinates even when their cells have not been materialized. */
export function shiftValidationSourceRange(range: Immutable<CellRange>, shift: CellShift) {
  if (spansWholeAxis(range, "row") || spansWholeAxis(range, "col")) return range;
  const reference = new CellShift(shift.kind, shift.axis, shift.axis === "row" ? MAX_ROWS : MAX_COLS,
    shift.index, shift.count, shift.orthogonalStart, shift.orthogonalEnd);
  validateCellShiftRectangularReference(range, reference);
  const mapped = reference.mapRange(range);
  return mapped ? {...range, ...mapped} : null;
}
