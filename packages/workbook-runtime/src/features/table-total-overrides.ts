import { getSpreadsheetTableTotalRowIndex } from "@msheet/core/tables";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { CellChange } from "../internal/cell-store";
import type { AuthoredTable, AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

/** Capture direct total-cell writes by stable column identity. The configured
 * aggregate remains available; explicitly choosing a total definition clears
 * this override. No worksheet coordinates are retained in literal overrides. */
export function prepareTableTotalOverrides(tables: Readonly<Record<string, Immutable<AuthoredTable>>>, sheetId: string,
  changes: readonly CellChange<AuthoredCell>[], budget: CalculationBudget, contentChangesOnly = false) {
  let next: Record<string, Immutable<AuthoredTable>> | undefined;
  for (const table of Object.values(tables)) {
    budget.charge("maxCellReads", 1);
    if (table.sheetId !== sheetId) continue;
    const row = getSpreadsheetTableTotalRowIndex(table);
    if (row === null) continue;
    let columns: Immutable<AuthoredTable["columns"][number]>[] | undefined;
    for (const change of changes) {
      budget.charge("maxCellReads", 1);
      const index = change.col - table.range.start.col;
      if (change.row !== row || index < 0 || index >= table.columns.length) continue;
      // Formatting may rewrite runs (part of content), but metadata-only edits
      // must not replace an aggregate definition with its materialized result.
      if (contentChangesOnly && equalData(change.before.present ? change.before.value.content : undefined,
        change.after.present ? change.after.value.content : undefined)) continue;
      const content = change.after.present ? change.after.value.content : {kind: "literal" as const, input: "", value: null};
      const column = table.columns[index];
      if (equalData(column.totalOverride, content)) continue;
      budget.charge("maxMaterializedCells", 1 + (columns ? 0 : table.columns.length));
      // Each entry is replaced before ownership; untouched entries are immutable.
      columns ??= [...table.columns];
      columns[index] = ownData({...column, totalOverride: content});
    }
    if (!columns) continue;
    if (!next) {budget.charge("maxMaterializedCells", Object.keys(tables).length); next = {...tables};}
    next[table.id] = ownData({...table, columns});
  }
  return next ? ownData(next) : tables;
}
