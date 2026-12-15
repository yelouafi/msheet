import {isCellCoordinate} from "@msheet/core/cell-address";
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
  if ((!isCellCoordinate(point.row, point.col) || !isCellCoordinate(next.row, next.col)))
    throw new TypeError("Invalid Pivot formula coordinate.");
  return next;
}
