import {equalData} from "./internal/equal-data";
import {readVisibleRanges} from "./read-visible-ranges";
import type {AuthoredSheet} from "./model/workbook";
import type {Immutable} from "./internal/owned-data";
import type {CalculationBudget} from "./model/calculation-limits";

/** Enforce the last-visible invariant against the final maps and outlines. */
export function checkRangeTransferVisibility(before: Immutable<AuthoredSheet> | undefined, after: Immutable<AuthoredSheet>,
  filteredRows: Readonly<Record<number, boolean>> | undefined, budget: CalculationBudget) {
  for (const vertical of [true, false]) {
    const field = vertical ? "hiddenRows" : "hiddenColumns", current = before?.[field] ?? {}, next = after[field] ?? {};
    let addsHidden = false;
    for (const key of Object.keys(next)) {
      budget.charge("maxExpressionSteps", 1);
      if (next[Number(key)] && !current[Number(key)]) {addsHidden = true; break;}
    }
    const groups = vertical ? "rowGroups" : "columnGroups";
    if (!addsHidden && equalData(before?.[groups], after[groups])) continue;
    const visibility = vertical ? {hiddenRows: next, filteredRows, rowGroups: after.rowGroups} : {hiddenColumns: next, columnGroups: after.columnGroups};
    const end = vertical ? {row: after.gridRows - 1, col: 0} : {row: 0, col: after.gridCols - 1};
    if (!readVisibleRanges(visibility, [{start: {row: 0, col: 0}, end}], budget).length)
      return {status: "rejected" as const, code: "lastVisibleAxisEntry", message: "Manual hiding must retain a visible row or column."};
  }
}
