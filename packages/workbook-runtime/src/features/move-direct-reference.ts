import {doBoundsIntersect, isBoundsContained, normalizeBounds, type RectBounds} from "@msheet/core/bounds";
import type {CellCoord, CellRange} from "@msheet/core/types";
import {ownData, type Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";

export interface DirectRangeMove {
  readonly sourceSheetId: string;
  readonly targetSheetId: string;
  readonly targetSheetName: string;
  readonly bounds: Immutable<RectBounds>;
  readonly start: Readonly<CellCoord>;
}

/** Stable-sheet direct reference projection for a prevalidated contiguous move.
 * Partial membership cannot be represented as one direct rectangular reference. */
export function moveDirectRangeReference(reference: {readonly sheetId: string; readonly range: Immutable<CellRange>},
  move: DirectRangeMove, budget: CalculationBudget) {
  budget.charge("maxDependencyEdges", 1);
  const bounds = normalizeBounds(reference.range);
  const sourceHit = reference.sheetId === move.sourceSheetId && doBoundsIntersect(move.bounds, bounds);
  const contained = sourceHit && isBoundsContained(move.bounds, bounds);
  const target = {topLeft: move.start, bottomRight: {row: move.start.row + move.bounds.bottomRight.row - move.bounds.topLeft.row,
    col: move.start.col + move.bounds.bottomRight.col - move.bounds.topLeft.col}};
  if (!contained && reference.sheetId === move.targetSheetId && doBoundsIntersect(target, bounds))
    throw new TypeError("A direct reference overlaps overwritten destination cells; updating this owner for that case is unsupported.");
  if (!sourceHit) return reference;
  if (!contained) throw new TypeError("A direct reference partially intersects the moved range.");
  const offset = (cell: Readonly<CellCoord>) => ({row: move.start.row + cell.row - move.bounds.topLeft.row,
    col: move.start.col + cell.col - move.bounds.topLeft.col});
  budget.charge("maxMaterializedCells", 1);
  return ownData({sheetId: move.targetSheetId, range: {start: offset(reference.range.start), end: offset(reference.range.end),
    ...(reference.range.sheet === undefined ? {} : {sheet: move.targetSheetName})}});
}
