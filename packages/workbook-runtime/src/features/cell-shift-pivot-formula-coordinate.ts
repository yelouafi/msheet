import {isCellCoordinate} from "@msheet/core/cell-address";
import type { CellCoord } from "@msheet/core/types";
import type { CellShift } from "../internal/cell-shift";
import type { Immutable } from "../internal/owned-data";

/** Report owners cannot disappear. A rule-wide threshold basis can survive
 * deletion at its boundary, independently of generated membership. */
export function projectCellShiftPivotFormulaCoordinate(point: Immutable<CellCoord>, shift: CellShift, threshold = false) {
  const mapped = shift.mapCoordinate(point);
  if (!mapped && (!threshold || shift.kind === "insert")) throw new TypeError("Invalid Pivot formula coordinate.");
  const next = mapped ?? {...point, [shift.axis]: Math.min(shift.index, shift.size - 1)};
  if (!isCellCoordinate(next.row, next.col))
    throw new TypeError("Invalid Pivot formula coordinate.");
  return next;
}
