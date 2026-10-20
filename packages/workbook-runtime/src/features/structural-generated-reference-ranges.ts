import {isCellCoordinate} from "@msheet/core/cell-address";
import type { SelectionRange } from "@msheet/core/types";
import { referenceAxisSplice, type AxisSplice } from "../internal/axis-splice";
import { ownData, type Immutable } from "../internal/owned-data";
import { unionRuleRanges } from "../internal/row-range-permutation";
import { projectStructuralRange } from "../internal/structural-range";
import type { CalculationBudget } from "../model/calculation-limits";

import type { GeneratedReferenceRegion as Region } from "../model/generated-reference-region";
function normalized(range: Immutable<SelectionRange>): SelectionRange {
  if (![range.start, range.end].every(point => isCellCoordinate(point.row, point.col)))
    throw new TypeError("Invalid generated reference coordinate.");
  return {start: {row: Math.min(range.start.row, range.end.row), col: Math.min(range.start.col, range.end.col)},
    end: {row: Math.max(range.start.row, range.end.row), col: Math.max(range.start.col, range.end.col)}};
}
function intersection(a: SelectionRange, b: SelectionRange): SelectionRange | undefined {
  const start = {row: Math.max(a.start.row, b.start.row), col: Math.max(a.start.col, b.start.col)};
  const end = {row: Math.min(a.end.row, b.end.row), col: Math.min(a.end.col, b.end.col)};
  return start.row <= end.row && start.col <= end.col ? {start, end} : undefined;
}

/** Reference geometry on one edited sheet. Generated rectangles retain offsets
 * within their report; the remaining worksheet pieces follow the axis splice.
 * Return an exact union, not a bounding rectangle that includes unrelated cells.
 * Formula syntax and refreshed semantic output are separate participants. */
export function projectStructuralGeneratedReferenceRanges(range: Immutable<SelectionRange>, regions: readonly Region[],
  axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget) {
  if (axis !== "row" && axis !== "col") throw new TypeError("Invalid worksheet axis.");
  budget.charge("maxMaterializedCells", regions.length + 1);
  splice = referenceAxisSplice(splice, axis);
  const ids = new Set<string>();
  const owners = regions.map(region => {
    if (!region.id || ids.has(region.id)) throw new TypeError("Invalid generated reference owner identity.");
    budget.charge("maxExpressionSteps", region.id.length); ids.add(region.id);
    const source = normalized(region.range), destination = normalized({start: region.destination, end: region.destination}).start;
    normalized({start: destination, end: {row: destination.row + (source.end.row - source.start.row),
      col: destination.col + (source.end.col - source.start.col)}});
    return {source, delta: {row: destination.row - source.start.row, col: destination.col - source.start.col}};
  });
  for (let i = 0; i < owners.length; i++) for (let j = 0; j < i; j++) {
    budget.charge("maxDependencyEdges", 1);
    if (intersection(owners[i].source, owners[j].source)) throw new TypeError("Overlapping generated reference owners.");
  }
  let worksheet = [normalized(range)];
  const mapped: SelectionRange[] = [];
  for (const {source, delta} of owners) {
    const remaining: SelectionRange[] = [];
    for (const piece of worksheet) {
      budget.charge("maxDependencyEdges", 1);
      const hit = intersection(piece, source);
      if (!hit) {remaining.push(piece); continue;}
      budget.charge("maxMaterializedCells", 1);
      mapped.push({start: {row: hit.start.row + delta.row, col: hit.start.col + delta.col},
        end: {row: hit.end.row + delta.row, col: hit.end.col + delta.col}});
      const emit = (top: number, left: number, bottom: number, right: number) => {
        if (top > bottom || left > right) return;
        budget.charge("maxMaterializedCells", 1);
        remaining.push({start: {row: top, col: left}, end: {row: bottom, col: right}});
      };
      emit(piece.start.row, piece.start.col, hit.start.row - 1, piece.end.col);
      emit(hit.end.row + 1, piece.start.col, piece.end.row, piece.end.col);
      emit(hit.start.row, piece.start.col, hit.end.row, hit.start.col - 1);
      emit(hit.start.row, hit.end.col + 1, hit.end.row, piece.end.col);
    }
    worksheet = remaining;
  }
  for (const piece of worksheet) {
    budget.charge("maxDependencyEdges", 1);
    const next = projectStructuralRange(piece, axis, splice, "reference");
    if (next) {budget.charge("maxMaterializedCells", 1); mapped.push(next);}
  }
  return ownData(unionRuleRanges(mapped, budget));
}
