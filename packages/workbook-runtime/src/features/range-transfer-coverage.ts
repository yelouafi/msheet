import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import type {CellRange, CellCoord} from "@msheet/core/types";
import type {RectBounds} from "@msheet/core/bounds";
import {ownData, type Immutable} from "../internal/owned-data";
import {unionRuleRanges} from "../internal/row-range-permutation";
import type {CalculationBudget} from "../model/calculation-limits";
import {getCopyRangeGeometry} from "./copy-range-geometry";
type Grid = {readonly rows: number; readonly cols: number};

/** Rectangle-level coverage only. Rule identity, priority and formula anchors
 * belong to the rule participant and must never be inferred from clipped ranges. */
function partition(ranges: readonly Immutable<CellRange>[], bounds: Immutable<RectBounds>, _grid: Grid, budget: CalculationBudget) {
  const inside: CellRange[] = [], outside: CellRange[] = [];
  const add = (target: CellRange[], top: number, left: number, bottom: number, right: number) => {
    if (top > bottom || left > right) return;
    budget.charge("maxMaterializedCells", 1);
    target.push({start: {row: top, col: left}, end: {row: bottom, col: right}});
  };
  for (const range of ranges) {
    budget.charge("maxCellReads", 1);
    if (range.sheet !== undefined || ![range.start.row, range.start.col, range.end.row, range.end.col].every(value => Number.isSafeInteger(value) && value >= 0)
      || Math.max(range.start.row, range.end.row) >= MAX_ROWS || Math.max(range.start.col, range.end.col) >= MAX_COLS)
      throw new TypeError("Rule coverage must be local and inside its worksheet.");
    const top = Math.min(range.start.row, range.end.row), bottom = Math.max(range.start.row, range.end.row);
    const left = Math.min(range.start.col, range.end.col), right = Math.max(range.start.col, range.end.col);
    const t = Math.max(top, bounds.topLeft.row), b = Math.min(bottom, bounds.bottomRight.row);
    const l = Math.max(left, bounds.topLeft.col), r = Math.min(right, bounds.bottomRight.col);
    if (t > b || l > r) {add(outside, top, left, bottom, right); continue;}
    add(inside, t, l, b, r);
    add(outside, top, left, t - 1, right); add(outside, b + 1, left, bottom, right);
    add(outside, t, left, b, l - 1); add(outside, t, r + 1, b, right);
  }
  return {inside, outside};
}

export function getCopiedRuleRanges(ranges: readonly Immutable<CellRange>[], source: Grid, destination: Grid,
  bounds: Immutable<RectBounds>, start: Readonly<CellCoord>, budget: CalculationBudget) {
  const geometry = getCopyRangeGeometry(source, destination, bounds, start);
  const selected = partition(ranges, bounds, source, budget).inside;
  const rowOffset = start.row - geometry.from.row, colOffset = start.col - geometry.from.col;
  budget.charge("maxMaterializedCells", selected.length);
  return ownData(unionRuleRanges(selected.map(range => ({
    start: {row: range.start.row + rowOffset, col: range.start.col + colOffset},
    end: {row: range.end.row + rowOffset, col: range.end.col + colOffset},
  })), budget));
}

export function getRemainingRuleRanges(ranges: readonly Immutable<CellRange>[], grid: Grid,
  overwritten: Immutable<RectBounds>, budget: CalculationBudget) {
  getCopyRangeGeometry(grid, grid, overwritten, overwritten.topLeft);
  return ownData(unionRuleRanges(partition(ranges, overwritten, grid, budget).outside, budget));
}
