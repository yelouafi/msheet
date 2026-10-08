import type { RectBounds } from "@msheet/core/bounds";
import type { SelectionRange } from "@msheet/core/types";
import { coalesceSelectionRanges } from "@msheet/core/selection";
import type { CalculationBudget } from "../model/calculation-limits";
import { ownData, type Immutable } from "./owned-data";

/** Compact rectangle union with measured sweep/ordering work. Never enumerate
 * the cells contained in a rectangle or reserve a quadratic worst case. */
export function unionRuleRanges(ranges: readonly SelectionRange[], budget: CalculationBudget) {
  const result = coalesceSelectionRanges(ranges, {charge: units => budget.charge("maxDependencyEdges", units)});
  budget.charge("maxMaterializedCells", result.length);
  return result;
}

/** Group destination coverage by displacement. The caller supplies the private,
 * validated bijection; outside pieces always retain displacement zero. */
export function prepareRowRangeGroups(ranges: readonly Immutable<SelectionRange>[], bounds: Immutable<RectBounds>,
  destinations: ReadonlyMap<number, number>, budget: CalculationBudget) {
  const groups = new Map<number, SelectionRange[]>();
  const add = (offset: number, top: number, left: number, bottom: number, right: number) => {
    if (top > bottom || left > right) return;
    budget.charge("maxMaterializedCells", 1);
    const group = groups.get(offset) ?? [];
    group.push({start: {row: top, col: left}, end: {row: bottom, col: right}});
    groups.set(offset, group);
  };
  for (const range of ranges) {
    budget.charge("maxCellReads", 1);
    if (![range.start.row, range.start.col, range.end.row, range.end.col].every(value => Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER))
      throw new TypeError("Invalid rule range.");
    const top = Math.min(range.start.row, range.end.row), bottom = Math.max(range.start.row, range.end.row);
    const left = Math.min(range.start.col, range.end.col), right = Math.max(range.start.col, range.end.col);
    const t = Math.max(top, bounds.topLeft.row), b = Math.min(bottom, bounds.bottomRight.row);
    const l = Math.max(left, bounds.topLeft.col), r = Math.min(right, bounds.bottomRight.col);
    if (t > b || l > r) { add(0, top, left, bottom, right); continue; }
    add(0, top, left, t - 1, right);
    add(0, b + 1, left, bottom, right);
    add(0, t, left, b, l - 1);
    add(0, t, r + 1, b, right);
    for (let row = t; row <= b; row++) {
      budget.charge("maxCellReads", 1);
      const destination = destinations.get(row);
      if (destination === undefined) throw new TypeError("Incomplete row permutation.");
      add(destination - row, destination, l, destination, r);
    }
  }
  return ownData([...groups].sort(([a], [b]) => a === b ? 0 : a === 0 ? -1 : b === 0 ? 1 : a - b)
    .map(([offset, group]) => ({offset, ranges: unionRuleRanges(group, budget)})));
}
