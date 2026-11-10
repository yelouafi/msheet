import {WHOLE_AXIS_END, spansWholeAxis} from "@msheet/core/cell-address";
import type {RectBounds} from "@msheet/core/bounds";
import type {CellRange} from "@msheet/core/types";
import type {CalculationBudget} from "../model/calculation-limits";

/** Dimensions covered to the worksheet edge by a captured axis. */
export function axisSpans(axis: "columns" | "rows" | "sheet" | undefined) {
  return {rows: axis === "columns" || axis === "sheet", cols: axis === "rows" || axis === "sheet"};
}
export const AXIS_PASTE_EDGE_MESSAGE = "Axis paste must start at the worksheet edge.";

export interface AxisInterval {readonly start: number; readonly end: number}
export interface WholeAxisRanges {
  readonly partialRanges: readonly CellRange[];
  readonly cellRanges: readonly CellRange[];
  readonly wholeRows: readonly AxisInterval[];
  readonly wholeColumns: readonly AxisInterval[];
  readonly wholeSheet: boolean;
}

/** Whether worksheet-space axis coverage intersects these finite bounds. */
export function touchesWholeAxes(resolved: WholeAxisRanges, bounds: RectBounds, budget: CalculationBudget): boolean {
  const intersects = (intervals: readonly AxisInterval[], low: number, high: number) => intervals.some(interval => {
    budget.charge("maxExpressionSteps", 1); return interval.start <= high && interval.end >= low;
  });
  return resolved.wholeSheet || intersects(resolved.wholeRows, bounds.topLeft.row, bounds.bottomRight.row)
    || intersects(resolved.wholeColumns, bounds.topLeft.col, bounds.bottomRight.col);
}

/** The sole decoder for the clear/format commands' worksheet-space sentinel. Ordinary
 * finite-grid ranges retain their existing meaning, even if they span the grid. */
export function resolveWholeAxisRanges(ranges: readonly CellRange[], grid: {readonly rows: number; readonly cols: number},
  budget: CalculationBudget): WholeAxisRanges {
  if (!Array.isArray(ranges)) throw new TypeError("Expected cell ranges.");
  const partialRanges: CellRange[] = [], cellRanges: CellRange[] = [], wholeRows: AxisInterval[] = [], wholeColumns: AxisInterval[] = [];
  let wholeSheet = false;
  for (const range of ranges) {
    budget.charge("maxExpressionSteps", 1);
    const columns = !!range?.start && !!range.end && spansWholeAxis(range, "row");
    const rows = !!range?.start && !!range.end && spansWholeAxis(range, "col");
    if (!range?.start || !range.end || range.sheet !== undefined
      || ![range.start.row, range.end.row].every(n => Number.isSafeInteger(n) && n >= 0 && n <= WHOLE_AXIS_END.row)
      || ![range.start.col, range.end.col].every(n => Number.isSafeInteger(n) && n >= 0 && n <= WHOLE_AXIS_END.col)
      || (!rows && !columns) && (range.start.row >= grid.rows || range.end.row >= grid.rows
        || range.start.col >= grid.cols || range.end.col >= grid.cols))
      throw new TypeError("Cell ranges must be local and inside the worksheet.");
    const top = Math.min(range.start.row, range.end.row), bottom = Math.max(range.start.row, range.end.row);
    const left = Math.min(range.start.col, range.end.col), right = Math.max(range.start.col, range.end.col);
    if (rows && columns) wholeSheet = true;
    else {
      if (rows) wholeRows.push({start: top, end: bottom});
      if (columns) wholeColumns.push({start: left, end: right});
    }
    if (!rows && !columns) partialRanges.push(range);
    const endRow = Math.min(bottom, grid.rows - 1), endCol = Math.min(right, grid.cols - 1);
    if (top <= endRow && left <= endCol) cellRanges.push({start: {row: top, col: left}, end: {row: endRow, col: endCol}});
  }
  function merge(intervals: AxisInterval[]): AxisInterval[] {
    intervals.sort((a, b) => a.start - b.start);
    const result: AxisInterval[] = [];
    for (const interval of intervals) {
      budget.charge("maxExpressionSteps", 1);
      const previous = result.at(-1);
      if (previous && interval.start <= previous.end + 1) result[result.length - 1] = {start: previous.start, end: Math.max(previous.end, interval.end)};
      else result.push(interval);
    }
    return result;
  }
  return {partialRanges, cellRanges, wholeRows: merge(wholeRows), wholeColumns: merge(wholeColumns), wholeSheet};
}
