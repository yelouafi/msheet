import {prepareAxisVisibilityRanges, clearAxisVisibilityRanges} from "./axis-visibility";
import type {Immutable} from "../internal/owned-data";
import type {AuthoredTable, AuthoredRangeFilter, AuthoredSheet} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";
import {equalData} from "../internal/equal-data";
import {ownData} from "../internal/owned-data";

/** Project only existing excluded rows. Newly admitted body rows start visible. */
export function prepareFilterSnapshotRows(previous: Readonly<Record<number, true>>,
  body: {readonly top: number; readonly bottom: number}, budget: CalculationBudget,
  map: (row: number) => number | null = row => row): Readonly<Record<number, true>> {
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

/** The body excludes headers and totals, for both kinds of filter owner. */
export function filterBody(owner: Pick<AuthoredRangeFilter, "range" | "hasHeaders"> & {readonly hasTotals?: boolean; readonly showTotals?: boolean}) {
  return {top: owner.range.start.row + Number(owner.hasHeaders), bottom: owner.range.end.row - Number(owner.hasTotals ?? !!owner.showTotals)};
}

/** Filter applications/drops clear only manual flags inside this body. */
export function clearManualRowsInBody(sheet: Immutable<AuthoredSheet>, body: {readonly top: number; readonly bottom: number}, budget: CalculationBudget): Immutable<AuthoredSheet> {
  const previous = sheet.hiddenRows;
  if (!previous) return sheet;
  const hiddenRows = clearAxisVisibilityRanges(previous, [{start: body.top, end: body.bottom}], budget, true);
  return hiddenRows === previous ? sheet : ownData({...sheet, hiddenRows});
}

/** Manual row unhide visits exactly the owners unioned by readSheetFilteredRows.
 * Requests have already passed axis validation; sparse ranges never expand. */
export function clearSnapshotRows(document: {
  readonly sheets: Readonly<Record<string, Immutable<AuthoredSheet>>>;
  readonly tables: Readonly<Record<string, Immutable<AuthoredTable>>>;
}, sheetId: string, rows: readonly {readonly start: number; readonly end: number}[], budget: CalculationBudget) {
  if (!rows.length) return document;
  const ranges = prepareAxisVisibilityRanges(document.sheets[sheetId].gridRows, rows, budget);
  const clear = (previous: Readonly<Record<number, true>>) => clearAxisVisibilityRanges(previous, ranges, budget);
  const sheet = document.sheets[sheetId];
  let filters = sheet.filters, tables = document.tables;
  for (const [id, filter] of Object.entries(sheet.filters ?? {})) {
    budget.charge("maxCellReads", 1);
    const hiddenRows = clear(filter.hiddenRows);
    if (hiddenRows !== filter.hiddenRows) filters = {...filters, [id]: ownData({...filter, hiddenRows})};
  }
  for (const [id, table] of Object.entries(document.tables)) {
    budget.charge("maxCellReads", 1);
    if (table.sheetId !== sheetId || !table.filter) continue;
    const hiddenRows = clear(table.filter.hiddenRows);
    if (hiddenRows !== table.filter.hiddenRows) tables = {...tables, [id]: ownData({...table, filter: {...table.filter, hiddenRows}})};
  }
  return filters === sheet.filters && tables === document.tables ? document : ownData({...document, tables,
    sheets: filters === sheet.filters ? document.sheets : {...document.sheets, [sheetId]: {...sheet, filters}}});
}
