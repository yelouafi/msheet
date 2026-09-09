import type {CellCoord, CellRange} from "@msheet/core/types";
import {isCoordInBounds, normalizeBounds, type RectBounds} from "@msheet/core/bounds";
import {ownData, type Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";

export type FillDirection = "down" | "up" | "left" | "right";
export interface FillRangeGeometry {
  readonly repeating?: boolean;
  readonly bounds: Immutable<RectBounds>;
  readonly source: Immutable<RectBounds>;
  readonly target: Immutable<RectBounds> | null;
  readonly axis: "row" | "col";
  readonly sourceIndex: number;
  readonly direction: FillDirection;
}

/** Directional fill repeats or extends the leading edge of the selected range.
 * This compact plan preserves independent lanes without enumerating cells.
 * Drag autofill has a separate repeating-block source contract. */
export function prepareFillRangeGeometry(range: Immutable<CellRange>, direction: FillDirection,
  grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget): Immutable<FillRangeGeometry> {
  if (!["down", "up", "left", "right"].includes(direction)) throw new TypeError("Invalid fill direction.");
  if (!range?.start || !range.end || range.sheet !== undefined
    || ![range.start.row, range.start.col, range.end.row, range.end.col].every(value => Number.isSafeInteger(value) && value >= 0)
    || ![grid.rows, grid.cols].every(value => Number.isSafeInteger(value) && value > 0 && value < Number.MAX_SAFE_INTEGER))
    throw new TypeError("Invalid fill geometry.");
  const bounds = normalizeBounds(range);
  if (bounds.bottomRight.row >= grid.rows || bounds.bottomRight.col >= grid.cols)
    throw new TypeError("Fill range is outside its worksheet.");
  const axis = direction === "down" || direction === "up" ? "row" : "col";
  const forward = direction === "down" || direction === "right";
  const sourceIndex = forward ? bounds.topLeft[axis] : bounds.bottomRight[axis];
  const source = {topLeft: {...bounds.topLeft, [axis]: sourceIndex}, bottomRight: {...bounds.bottomRight, [axis]: sourceIndex}};
  const target = bounds.topLeft[axis] === bounds.bottomRight[axis] ? null : {
    topLeft: {...bounds.topLeft, ...(forward ? {[axis]: sourceIndex + 1} : {})},
    bottomRight: {...bounds.bottomRight, ...(!forward ? {[axis]: sourceIndex - 1} : {})},
  };
  budget.charge("maxMaterializedCells", 1);
  return ownData({bounds, source, target, axis, sourceIndex, direction});
}

/** Read one destination's captured source and positive series distance. */
export function readFillSourceCoordinate(geometry: Immutable<FillRangeGeometry>, target: Readonly<CellCoord>, budget: CalculationBudget) {
  if (![target.row, target.col].every(value => Number.isSafeInteger(value) && value >= 0)
    || !geometry.target || !isCoordInBounds(geometry.target, target)) throw new TypeError("Cell is outside the fill destination.");
  budget.charge("maxMaterializedCells", 1);
  const period = geometry.source.bottomRight[geometry.axis] - geometry.source.topLeft[geometry.axis] + 1;
  const sourceIndex = geometry.repeating
    ? geometry.source.topLeft[geometry.axis] + ((target[geometry.axis] - geometry.source.topLeft[geometry.axis]) % period + period) % period
    : geometry.sourceIndex;
  return ownData({source: {...target, [geometry.axis]: sourceIndex}, distance: Math.abs(target[geometry.axis] - geometry.sourceIndex)});
}
