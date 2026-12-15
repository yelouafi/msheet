import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import {AxisSplice} from "../internal/axis-splice";
import {projectStructuralRange} from "../internal/structural-range";
import type { SelectionRange } from "@msheet/core/types";
import { CellShift } from "../internal/cell-shift";
import type { Immutable } from "../internal/owned-data";
import { unionRuleRanges } from "../internal/row-range-permutation";
import type { CalculationBudget } from "../model/calculation-limits";
import { insertedRuleCoverage } from "./structural-formula-bindings";

/** Exact cell ownership, including interior insertion inheritance. Reference
 * bounding rectangles are unsuitable here: they would admit untouched cells. */
export function prepareCellShiftRuleRanges(current: readonly Immutable<SelectionRange>[], shift: CellShift, budget: CalculationBudget) {
  shift = new CellShift(shift.kind, shift.axis, shift.axis === "row" ? MAX_ROWS : MAX_COLS,
    shift.index, shift.count, shift.orthogonalStart, shift.orthogonalEnd);
  const axis = shift.axis, other = axis === "row" ? "col" : "row";
  const coverage = unionRuleRanges(current, budget), result: SelectionRange[] = [], lane: SelectionRange[] = [];
  for (const range of coverage) {
    budget.charge("maxCellReads", 1);
    const first = Math.max(range.start[other], shift.orthogonalStart), last = Math.min(range.end[other], shift.orthogonalEnd);
    if (first > last) {budget.charge("maxMaterializedCells", 1); result.push(range); continue;}
    const inside = {start: {...range.start, [other]: first}, end: {...range.end, [other]: last}};
    budget.charge("maxMaterializedCells", 1); lane.push(inside);
    if (range.start[other] < first) {
      budget.charge("maxMaterializedCells", 1);
      result.push({start: range.start, end: {...range.end, [other]: first - 1}});
    }
    if (last < range.end[other]) {
      budget.charge("maxMaterializedCells", 1);
      result.push({start: {...range.start, [other]: last + 1}, end: range.end});
    }
    const moved = projectStructuralRange(inside, axis, new AxisSplice(shift.kind, shift.size, shift.index, shift.count), "worksheet");
    if (moved) result.push(moved);
  }
  return unionRuleRanges([...result, ...insertedRuleCoverage(lane, axis, shift, budget, true)], budget);
}
