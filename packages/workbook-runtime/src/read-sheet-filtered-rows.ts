import type {AuthoredSheet, AuthoredTable} from "./model/workbook";
import type {Immutable} from "./internal/owned-data";

const empty: NonNullable<Immutable<AuthoredSheet>["filters"]> = Object.freeze({});
const unions = new WeakMap<object, WeakMap<object, Map<string, Readonly<Record<number, boolean>>>>>();

/** Sheet visibility is a derived union of authored per-region snapshots.
 * Immutable filter/table identities keep reads stable across unrelated edits. */
export function readSheetFilteredRows(document: {
  readonly sheets: Readonly<Record<string, Immutable<Pick<AuthoredSheet, "filters">>>>;
  readonly tables: Readonly<Record<string, Immutable<Pick<AuthoredTable, "sheetId" | "filter">>>>;
}, sheetId: string): Readonly<Record<number, boolean>> {
  const filters = document.sheets[sheetId]?.filters ?? empty;
  let byTables = unions.get(filters);
  if (!byTables) unions.set(filters, byTables = new WeakMap());
  let bySheet = byTables.get(document.tables);
  if (!bySheet) byTables.set(document.tables, bySheet = new Map());
  const cached = bySheet.get(sheetId);
  if (cached) return cached;
  const rows: Record<number, boolean> = {};
  for (const filter of Object.values(filters)) Object.assign(rows, filter.hiddenRows);
  for (const table of Object.values(document.tables)) if (table.sheetId === sheetId) Object.assign(rows, table.filter?.hiddenRows);
  const result = Object.freeze(rows);
  bySheet.set(sheetId, result);
  return result;
}
