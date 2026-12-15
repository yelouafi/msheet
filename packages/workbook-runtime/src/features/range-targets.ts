import {packCellKey, type CellKey} from "@msheet/core/cell-address";
import type { CellRange, CellCoord } from "@msheet/core/types";
import { normalizeBounds, isCoordInBounds } from "@msheet/core/bounds";
import { ownData, type Immutable } from "../internal/owned-data";
import { CalculationLimitError, type CalculationBudget } from "../model/calculation-limits";

export function prepareRangeBounds(ranges: readonly Immutable<CellRange>[],
  grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget) {
  if (!Array.isArray(ranges)) throw new TypeError("Expected cell ranges.");
  return ranges.map(range => {
    budget.charge("maxCellReads", 1);
    if (!range?.start || !range.end || range.sheet !== undefined
      || ![range.start.row, range.end.row].every(n => Number.isSafeInteger(n) && n >= 0 && n < grid.rows)
      || ![range.start.col, range.end.col].every(n => Number.isSafeInteger(n) && n >= 0 && n < grid.cols))
      throw new TypeError("Cell ranges must be local and inside the worksheet.");
    budget.charge("maxMaterializedCells", 1);
    const bounds = normalizeBounds(range);
    // Rectangular coverage still reserves selected-cell resources even when
    // sparse execution avoids constructing the corresponding coordinate list.
    const rows = bounds.bottomRight.row - bounds.topLeft.row + 1, cols = bounds.bottomRight.col - bounds.topLeft.col + 1;
    for (const limit of ["maxCellReads", "maxMaterializedCells"] as const) {
      if (rows > budget.remaining(limit) / cols) throw new CalculationLimitError(limit);
      budget.charge(limit, rows * cols);
    }
    return bounds;
  });
}

/** Resolve a local range union to unique merge anchors within the command budget. */
export function prepareRangeTargets(ranges: readonly Immutable<CellRange>[],
  grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget,
  merges: Readonly<Record<string, Immutable<CellRange>>> = {}) {
  if (!Array.isArray(ranges)) throw new TypeError("Expected cell ranges.");
  const targets: CellCoord[] = [], seen = new Set<CellKey>();
  const regions = Object.values(merges).map(range => {
    budget.charge("maxMaterializedCells", 1);
    return normalizeBounds(range);
  });
  for (const range of ranges) {
    budget.charge("maxCellReads", 1);
    if (!range?.start || !range.end || range.sheet !== undefined
      || ![range.start.row, range.end.row].every(n => Number.isSafeInteger(n) && n >= 0 && n < grid.rows)
      || ![range.start.col, range.end.col].every(n => Number.isSafeInteger(n) && n >= 0 && n < grid.cols))
      throw new TypeError("Cell ranges must be local and inside the worksheet.");
    const {topLeft, bottomRight} = normalizeBounds(range);
    for (let row = topLeft.row; row <= bottomRight.row; row++) for (let col = topLeft.col; col <= bottomRight.col; col++) {
      budget.charge("maxCellReads", 1);
      let target = {row, col};
      for (const region of regions) {
        budget.charge("maxDependencyEdges", 1);
        if (isCoordInBounds(region, target)) { target = region.topLeft; break; }
      }
      const key = packCellKey(target.row, target.col);
      if (seen.has(key)) continue;
      budget.charge("maxMaterializedCells", 2);
      seen.add(key); targets.push(target);
    }
  }
  return ownData(targets);
}
