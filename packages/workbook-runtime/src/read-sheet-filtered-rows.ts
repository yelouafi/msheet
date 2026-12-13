import {activeFilterRegions} from "./features/filter-visibility";
import {createUnmeteredBudget} from "./model/calculation-limits";
import type {AuthoredSheet, AuthoredTable} from "./model/workbook";
import type {Immutable} from "./internal/owned-data";

const empty: NonNullable<Immutable<AuthoredSheet>["filters"]> = Object.freeze({});
type SheetMemo<T> = WeakMap<object, WeakMap<object, Map<string, T>>>;
const unions: SheetMemo<Readonly<Record<number, boolean>>> = new WeakMap();

function readMemo<T>(memo: SheetMemo<T>, filters: object, tables: object, sheetId: string, read: () => T): T {
  let byTables = memo.get(filters);
  if (!byTables) memo.set(filters, byTables = new WeakMap());
  let bySheet = byTables.get(tables);
  if (!bySheet) byTables.set(tables, bySheet = new Map());
  const cached = bySheet.get(sheetId);
  if (cached !== undefined) return cached;
  const result = read();
  bySheet.set(sheetId, result);
  return result;
}

/** Sheet visibility is a derived union of authored per-region snapshots.
 * Immutable filter/table identities keep reads stable across unrelated edits. */
export function readSheetFilteredRows(document: {
  readonly sheets: Readonly<Record<string, Immutable<Pick<AuthoredSheet, "filters">>>>;
  readonly tables: Readonly<Record<string, Immutable<Pick<AuthoredTable, "sheetId" | "filter">>>>;
}, sheetId: string): Readonly<Record<number, boolean>> {
  const filters = document.sheets[sheetId]?.filters ?? empty;
  return readMemo(unions, filters, document.tables, sheetId, () => {
    const rows: Record<number, boolean> = {};
    for (const filter of Object.values(filters)) Object.assign(rows, filter.hiddenRows);
    for (const table of Object.values(document.tables)) if (table.sheetId === sheetId) Object.assign(rows, table.filter?.hiddenRows);
    return Object.freeze(rows);
  });
}

const modes: SheetMemo<boolean> = new WeakMap();

/** One owner for sheet filter mode: active criteria, even with an empty snapshot.
 * Memo construction is unmetered; callers charge their query independently. */
export function readSheetFilterMode(document: {
  readonly sheets: Readonly<Record<string, Immutable<Pick<AuthoredSheet, "id" | "filters">>>>;
  readonly tables: Readonly<Record<string, Immutable<AuthoredTable>>>;
}, sheetId: string): boolean {
  const filters = document.sheets[sheetId]?.filters ?? empty;
  return readMemo(modes, filters, document.tables, sheetId, () =>
    activeFilterRegions({id: sheetId, filters}, Object.values(document.tables), createUnmeteredBudget()).length > 0);
}

export const EMPTY_ROW_VISIBILITY = Object.freeze({filteredRows: Object.freeze({}), hiddenRows: Object.freeze({}), rowGroups: Object.freeze([]), filterMode: false});

/** All sheet visibility that influences formula results, including criteria-only flips. */
export function readSheetRowVisibility(document: Parameters<typeof readSheetFilterMode>[0] & {
  readonly sheets: Readonly<Record<string, Immutable<AuthoredSheet>>>;
}, sheetId: string) {
  const sheet = document.sheets[sheetId];
  return {filteredRows: readSheetFilteredRows(document, sheetId), hiddenRows: sheet.hiddenRows ?? {}, rowGroups: sheet.rowGroups ?? [],
    filterMode: readSheetFilterMode(document, sheetId)};
}
