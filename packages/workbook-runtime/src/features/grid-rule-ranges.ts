import {normalizeBounds} from "@msheet/core/bounds";
import type {CellRange} from "@msheet/core/types";

/** Evaluation and grid read models consume the intersection, while authored
 * coverage and formula bases retain their worksheet coordinates. */
export function projectRuleRangeToGrid(range: Readonly<CellRange>, grid: {readonly rows: number; readonly cols: number}): CellRange | null {
  const {topLeft, bottomRight} = normalizeBounds(range);
  const end = {row: Math.min(bottomRight.row, grid.rows - 1), col: Math.min(bottomRight.col, grid.cols - 1)};
  return topLeft.row > end.row || topLeft.col > end.col ? null : {start: topLeft, end};
}
