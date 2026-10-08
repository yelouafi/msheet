import type { SpreadsheetTable } from "@msheet/core/types";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { AuthoredRangeFilter } from "../model/workbook";
import { prepareFilterDefinition } from "./filter-definition";

/** Preserve a table's active filtering as an independently addressed range.
 * The root assigns its region ID; no worksheet store is writable here. */
export function prepareTableRangeFilter(table: Immutable<SpreadsheetTable>, grid: {readonly rows: number; readonly cols: number},
  budget: CalculationBudget): Immutable<AuthoredRangeFilter> | undefined {
  if (!table.filter) return undefined;
  if (table.style?.showHeaderRow === false) throw new TypeError("A hidden-header table must not retain an active filter.");
  const filter = prepareFilterDefinition(table.range, grid, table.filter.criteria, budget);
  return ownData({...filter, hasHeaders: table.hasHeaders, hasTotals: table.showTotals === true,
    ...(table.filter.sort ? {sort: table.filter.sort} : {})});
}
