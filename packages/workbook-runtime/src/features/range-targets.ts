import type { CellRange, CellCoord } from "@msheet/core/types";
import { normalizeBounds, isCoordInBounds } from "@msheet/core/bounds";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Resolve a local range union to unique merge anchors within the command budget. */
export function prepareRangeTargets(ranges: readonly Immutable<CellRange>[],
  grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget,
  merges: Readonly<Record<string, Immutable<CellRange>>> = {}) {
  if (!Array.isArray(ranges)) throw new TypeError("Expected cell ranges.");
  const targets: CellCoord[] = [], seen = new Set<string>();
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
      const key = `${target.row}:${target.col}`;
      if (seen.has(key)) continue;
      budget.charge("maxMaterializedCells", 2);
      seen.add(key); targets.push(target);
    }
  }
  return ownData(targets);
}
