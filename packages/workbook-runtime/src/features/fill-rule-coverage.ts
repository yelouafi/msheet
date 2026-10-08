import {normalizeBounds, type RectBounds} from "@msheet/core/bounds";
import type {SelectionRange} from "@msheet/core/types";
import type {FillRangeGeometry} from "./fill-range-geometry";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {unionRuleRanges} from "../internal/row-range-permutation";

/** Each projected rectangle retains its donor mapping for historical formulas. */
export function* projectFillRuleCoverage(ranges: readonly Immutable<SelectionRange>[], geometry: Immutable<FillRangeGeometry>,
  targets: readonly Immutable<RectBounds>[], budget: CalculationBudget) {
  const axis = geometry.axis, other = axis === "row" ? "col" : "row";
  for (const range of ranges) {
    budget.charge("maxCellReads", 1);
    const bounds = normalizeBounds(range);
    const sourceFirst = Math.max(bounds.topLeft[axis], geometry.source.topLeft[axis]);
    const sourceLast = Math.min(bounds.bottomRight[axis], geometry.source.bottomRight[axis]);
    const first = Math.max(bounds.topLeft[other], geometry.source.topLeft[other]);
    const last = Math.min(bounds.bottomRight[other], geometry.source.bottomRight[other]);
    if (first > last || sourceFirst > sourceLast) continue;
    for (const target of targets) {
      budget.charge("maxExpressionSteps", 1);
      const start = Math.max(first, target.topLeft[other]), end = Math.min(last, target.bottomRight[other]);
      if (start > end) continue;
      if (!geometry.repeating || geometry.source.topLeft[axis] === geometry.source.bottomRight[axis]) {
        budget.charge("maxMaterializedCells", 1);
        yield {range: {start: {...target.topLeft, [other]: start}, end: {...target.bottomRight, [other]: end}},
          sourceStart: geometry.sourceIndex, destinationStart: target.topLeft[axis], copy: true};
        continue;
      }
      const period = geometry.source.bottomRight[axis] - geometry.source.topLeft[axis] + 1;
      const firstTile = Math.ceil((target.topLeft[axis] - sourceLast) / period);
      const lastTile = Math.floor((target.bottomRight[axis] - sourceFirst) / period);
      for (let tile = firstTile; tile <= lastTile; tile++) {
        budget.charge("maxMaterializedCells", 1);
        const offset = tile * period;
        const low = Math.max(target.topLeft[axis], sourceFirst + offset), high = Math.min(target.bottomRight[axis], sourceLast + offset);
        yield {range: {start: {...target.topLeft, [axis]: low, [other]: start}, end: {...target.bottomRight, [axis]: high, [other]: end}},
          sourceStart: low - offset, destinationStart: low, copy: false};
      }
    }
  }
}

/** One statistical population per source rule, even across repeated blocks. */
export function fillRuleCoverage(ranges: readonly Immutable<SelectionRange>[], geometry: Immutable<FillRangeGeometry>,
  targets: readonly Immutable<RectBounds>[], budget: CalculationBudget) {
  const result = [...projectFillRuleCoverage(ranges, geometry, targets, budget)].map(projection => projection.range);
  return ownData(unionRuleRanges(result, budget));
}
