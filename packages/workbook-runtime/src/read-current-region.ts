import type { CellCoord, CellRange } from "@msheet/core/types";
import { ownData } from "./internal/owned-data";
import { readCandidateCell } from "./features/candidate-cell";
import type { CalculationBudget } from "./model/calculation-limits";

export class CurrentRegionCellLimitError extends RangeError {
  readonly partialRange: Readonly<CellRange>;
  constructor(range: CellRange) {
    super("Current region exceeds the cell limit.");
    this.partialRange = ownData(range);
  }
}

/** Expand across adjacent nonempty rows/columns until blank boundaries enclose
 * the starting cell. Hidden and filtered data remain part of the region. */
export function readCurrentRegion(source: Parameters<typeof readCandidateCell>[0], cell: Readonly<CellCoord>,
  grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget, maxCells = Infinity): Readonly<CellRange> | null {
  let top = cell.row, bottom = cell.row, left = cell.col, right = cell.col;
  const checkArea = () => {
    if ((bottom - top + 1) * (right - left + 1) > maxCells)
      throw new CurrentRegionCellLimitError({start: {row: top, col: left}, end: {row: bottom, col: right}});
  };
  const hasContent = (row: number, col: number) => {
    const value = readCandidateCell(source, row, col, budget);
    if (!value) return false;
    budget.charge("maxExpressionSteps", value.input.length);
    return value.input.trim() !== "" || value.value !== null;
  };
  const rowHasContent = (row: number) => {
    for (let col = left; col <= right; col++) if (hasContent(row, col)) return true;
    return false;
  };
  const colHasContent = (col: number) => {
    for (let row = top; row <= bottom; row++) if (hasContent(row, col)) return true;
    return false;
  };
  let changed = true;
  while (changed) {
    changed = false;
    while (top > 0 && rowHasContent(top - 1)) {top--; checkArea(); changed = true;}
    while (bottom + 1 < grid.rows && rowHasContent(bottom + 1)) {bottom++; checkArea(); changed = true;}
    while (left > 0 && colHasContent(left - 1)) {left--; checkArea(); changed = true;}
    while (right + 1 < grid.cols && colHasContent(right + 1)) {right++; checkArea(); changed = true;}
  }
  for (let row = top; row <= bottom; row++) if (rowHasContent(row))
    return ownData({start: {row: top, col: left}, end: {row: bottom, col: right}});
  return null;
}
