import {readVisibleRanges} from "./read-visible-ranges";
import type {AuthoredSheet} from "./model/workbook";
import type {Immutable} from "./internal/owned-data";
import type {CalculationBudget} from "./model/calculation-limits";

/** Enforce the manual-hide invariant against the final transferred maps. */
export function checkRangeTransferVisibility(before: Immutable<AuthoredSheet> | undefined, after: Immutable<AuthoredSheet>,
  filteredRows: Readonly<Record<number, boolean>> | undefined, budget: CalculationBudget) {
  for (const vertical of [true, false]) {
    const field = vertical ? "hiddenRows" : "hiddenColumns", current = before?.[field] ?? {}, next = after[field] ?? {};
    let addsHidden = false;
    for (const key of Object.keys(next)) {
      budget.charge("maxExpressionSteps", 1);
      if (next[Number(key)] && !current[Number(key)]) {addsHidden = true; break;}
    }
    if (!addsHidden) continue;
    const visibility = vertical ? {hiddenRows: next, filteredRows, rowGroups: after.rowGroups} : {hiddenColumns: next, columnGroups: after.columnGroups};
    const end = vertical ? {row: after.gridRows - 1, col: 0} : {row: 0, col: after.gridCols - 1};
    if (!readVisibleRanges(visibility, [{start: {row: 0, col: 0}, end}], budget).length)
      return {status: "rejected" as const, code: "lastVisibleAxisEntry", message: "Manual hiding must retain a visible row or column."};
  }
}
