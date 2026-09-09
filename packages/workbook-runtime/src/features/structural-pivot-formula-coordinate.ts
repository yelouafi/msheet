import type { CellCoord } from "@msheet/core/types";
import type { AxisSplice } from "../internal/axis-splice";
import type { Immutable } from "../internal/owned-data";

/** A retained threshold basis is a formula coordinate, not a worksheet cell.
 * Moving a report to a smaller sheet must not erase that historical basis.
 * References in its formula still follow the fixed worksheet bounds. */
export function projectStructuralPivotFormulaCoordinate(point: Immutable<CellCoord>, axis: "row" | "col", splice: AxisSplice) {
  const value = point[axis];
  const destination = value < splice.index ? value : splice.kind === "insert" ? value + splice.count
    : value < splice.index + splice.count ? splice.index : value - splice.count;
  const next = {...point, [axis]: destination};
  if (![point.row, point.col, next.row, next.col].every(value => Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER))
    throw new TypeError("Invalid Pivot formula coordinate.");
  return next;
}
