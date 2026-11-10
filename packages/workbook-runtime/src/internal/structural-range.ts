import type { CellCoord, CellRange } from "@msheet/core/types";
import {WHOLE_AXIS_END, spansWholeAxis} from "@msheet/core/cell-address";
import type { AxisProjection } from "./axis-splice";
import { ownData, type Immutable } from "./owned-data";

/** Project one rectangle while retaining endpoint direction and qualification.
 * The caller resolves sheet ownership before invoking this local transform. */
export function projectStructuralRange(range: Immutable<CellRange>, axis: "row" | "col", splice: AxisProjection,
  coordinateSpace: "grid" | "reference" | "worksheet" = "grid"): Immutable<CellRange> | null {
  if (axis !== "row" && axis !== "col") throw new TypeError("Invalid worksheet axis.");
  const first = range.start[axis], last = range.end[axis];
  const interval = coordinateSpace === "worksheet" ? projectWorksheetRuleInterval(range, axis, splice)
    : coordinateSpace === "reference"
    ? splice.mapReferenceInterval(Math.min(first, last), Math.max(first, last))
    : splice.mapInterval(Math.min(first, last), Math.max(first, last));
  if (!interval) return null;
  const start = interval[first <= last ? 0 : 1], end = interval[first <= last ? 1 : 0];
  if (start === first && end === last) return range;
  return ownData({...range, start: {...range.start, [axis]: start}, end: {...range.end, [axis]: end}});
}

/** Worksheet coverage pins a whole interval, and retains a surviving sheet-edge
 * endpoint. A deleted orthogonal interval still disappears in its entirety. */
export function projectWorksheetRuleInterval(range: Immutable<CellRange>, axis: "row" | "col",
  splice: AxisProjection): readonly [number, number] | null {
  return projectWorksheetInterval(range, axis, splice, false);
}

/** Formula references share coverage pins, except that a last-cell point must
 * stay a point rather than grow into a range. */
export function projectWorksheetReferenceInterval(range: Immutable<CellRange>, axis: "row" | "col",
  splice: AxisProjection): readonly [number, number] | null {
  return projectWorksheetInterval(range, axis, splice, true);
}

function projectWorksheetInterval(range: Immutable<CellRange>, axis: "row" | "col", splice: AxisProjection,
  preservePoint: boolean): readonly [number, number] | null {
  const first = Math.min(range.start[axis], range.end[axis]), last = Math.max(range.start[axis], range.end[axis]);
  const edge = WHOLE_AXIS_END[axis];
  if (spansWholeAxis(range, axis)) return [0, edge];
  const interval = splice.mapReferenceInterval(first, last);
  return interval && (!preservePoint || first < last) && last === edge ? [interval[0], edge] : interval;
}

/** A leading rule basis follows coverage, including its worksheet-edge pin.
 * Interior or historical bases follow surviving physical coordinates. */
export function projectWorksheetRuleAnchor(anchor: Immutable<CellCoord>, ranges: readonly Immutable<CellRange>[],
  axis: "row" | "col", splice: AxisProjection): Immutable<CellCoord> | undefined {
  const other = axis === "row" ? "col" : "row";
  // Multiple areas can share this leading coordinate. Stored area order breaks
  // the tie, matching the first-area basis used when the anchor was implicit.
  const leading = ranges.find(range => Math.min(range.start[axis], range.end[axis]) === anchor[axis]
    && anchor[other] >= Math.min(range.start[other], range.end[other])
    && anchor[other] <= Math.max(range.start[other], range.end[other]));
  const mapped = leading ? projectWorksheetRuleInterval(leading, axis, splice)?.[0] : splice.mapIndex(anchor[axis]);
  return mapped === null || mapped === undefined ? undefined : {...anchor, [axis]: mapped};
}
