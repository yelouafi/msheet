import type { AxisProjection } from "./axis-splice";
import type { CellShift } from "./cell-shift";

/** Use only after proving an owner's orthogonal coverage is contained in the
 * shift lane. This adapter does not turn a local edit into a whole-sheet edit. */
export function cellShiftAxisProjection(shift: CellShift): AxisProjection {
  const point = (value: number) => shift.axis === "row" ? {row: value, col: shift.orthogonalStart} : {row: shift.orthogonalStart, col: value};
  const assertIndex = (value: number) => {
    if (!Number.isSafeInteger(value) || value < 0 || value >= shift.size) throw new TypeError("Coordinate outside the original cell shift axis.");
  };
  const mapReferenceInterval = (start: number, end: number): readonly [number, number] | null => {
    if (start > end) throw new TypeError("Expected an ordered cell shift interval.");
    const range = shift.mapRange({start: point(start), end: point(end)});
    return range ? Object.freeze([range.start[shift.axis], range.end[shift.axis]]) : null;
  };
  return Object.freeze({kind: shift.kind, size: shift.size, index: shift.index, count: shift.count, nextSize: shift.size,
    mapIndex(value: number) {assertIndex(value); return shift.mapCoordinate(point(value))?.[shift.axis] ?? null;},
    mapInterval(start: number, end: number) {assertIndex(start); assertIndex(end); return mapReferenceInterval(start, end);},
    mapReferenceInterval});
}
