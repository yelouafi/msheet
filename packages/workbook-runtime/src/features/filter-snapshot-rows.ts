import type {Immutable} from "../internal/owned-data";
import type {AuthoredTable, AuthoredRangeFilter} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";
import {equalData} from "../internal/equal-data";
import {ownData} from "../internal/owned-data";

/** Project only existing excluded rows. Newly admitted body rows start visible. */
export function prepareFilterSnapshotRows(previous: Readonly<Record<number, true>> | undefined,
  body: {readonly top: number; readonly bottom: number}, budget: CalculationBudget,
  map: (row: number) => number | null = row => row): Readonly<Record<number, true>> | undefined {
  if (previous === undefined) return previous;
  const next: Record<number, true> = {};
  for (const key of Object.keys(previous)) {
    budget.charge("maxCellReads", 1);
    const row = map(Number(key));
    if (row !== null && row >= body.top && row <= body.bottom) {
      budget.charge("maxMaterializedCells", 1);
      next[row] = true;
    }
  }
  return equalData(previous, next) ? previous : ownData(next);
}

/** Whole-row cut moves exclusion flags with the row metadata. Partial cell
 * moves do not participate; owner guards retain each filter's body geometry.
 * Cross-sheet cuts clear source and overwritten destination flags independently. */
export function prepareFilterRowMove(current: Readonly<Record<string, Immutable<AuthoredRangeFilter>>>,
  first: number, last: number, start: number, budget: CalculationBudget,
  role: "sameSheet" | "source" | "target" = "sameSheet") {
  const end = start + last - first, offset = start - first;
  const map = (row: number) => role !== "target" && row >= first && row <= last ? role === "source" ? null : row + offset :
    role !== "source" && row >= start && row <= end ? null : row;
  let changed = false;
  const filters = Object.fromEntries(Object.entries(current).map(([id, filter]) => {
    budget.charge("maxCellReads", 1);
    const hiddenRows = prepareFilterSnapshotRows(filter.hiddenRows,
      {top: filter.range.start.row + Number(filter.hasHeaders), bottom: filter.range.end.row - Number(filter.hasTotals)}, budget, map);
    if (hiddenRows === filter.hiddenRows) return [id, filter];
    budget.charge("maxMaterializedCells", 1);
    changed = true;
    return [id, ownData({...filter, hiddenRows})];
  }));
  return changed ? ownData(filters) : current;
}

/** Table owners use the same row projection and body clipping as range owners. */
export function prepareTableFilterRowMove(table: Immutable<AuthoredTable>,
  first: number, last: number, start: number, budget: CalculationBudget,
  role: "sameSheet" | "source" | "target" = "sameSheet") {
  if (!table.filter) return table;
  const projected = prepareFilterRowMove({table: {...table.filter, range: table.range,
    hasHeaders: table.hasHeaders, hasTotals: !!table.showTotals}}, first, last, start, budget, role).table;
  return projected.hiddenRows === table.filter.hiddenRows ? table : ownData({...table,
    filter: {...table.filter, hiddenRows: projected.hiddenRows}});
}
