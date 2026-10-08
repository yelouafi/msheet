import type { CellRange } from "@msheet/core/types";
import type { AxisProjection } from "./axis-splice";
import { ownData, type Immutable } from "./owned-data";

/** Project one rectangle while retaining endpoint direction and qualification.
 * The caller resolves sheet ownership before invoking this local transform. */
export function projectStructuralRange(range: Immutable<CellRange>, axis: "row" | "col", splice: AxisProjection,
  coordinateSpace: "grid" | "reference" = "grid"): Immutable<CellRange> | null {
  if (axis !== "row" && axis !== "col") throw new TypeError("Invalid worksheet axis.");
  const first = range.start[axis], last = range.end[axis];
  const interval = coordinateSpace === "reference"
    ? splice.mapReferenceInterval(Math.min(first, last), Math.max(first, last))
    : splice.mapInterval(Math.min(first, last), Math.max(first, last));
  if (!interval) return null;
  const start = interval[first <= last ? 0 : 1], end = interval[first <= last ? 1 : 0];
  if (start === first && end === last) return range;
  return ownData({...range, start: {...range.start, [axis]: start}, end: {...range.end, [axis]: end}});
}
