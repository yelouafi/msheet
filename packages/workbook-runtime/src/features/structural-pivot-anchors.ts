import type { CellCoord } from "@msheet/core/types";
import type { AuthoredPivot } from "../model/workbook";
import type { AxisSplice } from "../internal/axis-splice";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** A report owns its output independently of worksheet cells. If its anchor
 * coordinate is deleted, retain the report at the surviving deletion boundary.
 * Generated regions must be rebuilt and placement validated before publication. */
export function prepareStructuralPivotAnchors(pivots: Readonly<Record<string, Immutable<AuthoredPivot>>>,
  sheetId: string, axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget) {
  let result: Record<string, Immutable<AuthoredPivot>> | undefined;
  for (const [id, pivot] of Object.entries(pivots)) {
    budget.charge("maxCellReads", 1);
    if (pivot.sheetId !== sheetId) continue;
    const anchor = projectStructuralPivotAnchor(pivot.anchor, axis, splice);
    if (anchor[axis] === pivot.anchor[axis]) continue;
    if (!result) {budget.charge("maxMaterializedCells", Object.keys(pivots).length); result = {...pivots};}
    budget.charge("maxMaterializedCells", 1);
    result[id] = ownData({...pivot, anchor});
  }
  return result ? ownData(result) : pivots;
}

/** Shared report-origin policy; generated offsets are not worksheet cells. */
export function projectStructuralPivotAnchor(anchor: Immutable<CellCoord>, axis: "row" | "col", splice: AxisSplice) {
  if (axis !== "row" && axis !== "col") throw new TypeError("Invalid worksheet axis.");
  if (![anchor.row, anchor.col].every(value => Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER))
    throw new TypeError("Invalid Pivot anchor coordinate.");
  const mapped = splice.mapIndex(anchor[axis]);
  return {...anchor, [axis]: mapped ?? Math.min(splice.index, splice.nextSize - 1)};
}
