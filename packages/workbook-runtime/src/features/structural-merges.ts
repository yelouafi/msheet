import { cellKey } from "@msheet/core/cell-address";
import type { MergeRegion } from "@msheet/core/types";
import type { AxisSplice } from "../internal/axis-splice";
import { projectStructuralRange } from "../internal/structural-range";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Merge geometry only. Cell relocation owns anchor content: deleting the
 * anchor deletes its data, even when a smaller empty merge survives. */
export function prepareStructuralMerges(current: Readonly<Record<string, Immutable<MergeRegion>>>,
  axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget) {
  const result: Record<string, Immutable<MergeRegion>> = Object.create(null);
  let changed = false;
  for (const key in current) {
    if (!Object.hasOwn(current, key)) continue;
    budget.charge("maxCellReads", 1);
    const merge = current[key];
    if (key !== cellKey(merge.start.row, merge.start.col) || merge.start.row > merge.end.row || merge.start.col > merge.end.col)
      throw new TypeError("Invalid structural merge geometry.");
    const next = projectStructuralRange(merge, axis, splice);
    if (!next || next.start.row === next.end.row && next.start.col === next.end.col) {changed = true; continue;}
    const nextKey = cellKey(next.start.row, next.start.col);
    if (Object.hasOwn(result, nextKey)) throw new TypeError("Structural merges share an anchor.");
    budget.charge("maxMaterializedCells", 1);
    result[nextKey] = next;
    changed ||= next !== merge;
  }
  return changed ? ownData(result) : current;
}
