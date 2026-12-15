import {getWorkbookFilterPermissions} from "./workbook-filter-permissions";
import { ownData, type Immutable } from "@msheet/core/owned-data";
import { normalizeBounds } from "@msheet/core/bounds";
import { getSpreadsheetTableDataBodyBounds, normalizeSpreadsheetTableStyleOptions } from "@msheet/core/tables";
import type { WorksheetFilterCriterion, WorksheetColorTarget } from "@msheet/core/types";
import type { WorkbookCommand, WorkbookSnapshot, CommandRejection } from "@msheet/workbook-runtime";
import type { WorkbookSessionSnapshot } from "./workbook-session";

export type WorkbookTableFilterCommand =
  | {readonly kind: "session.sortTableColumns"; readonly tableId: string; readonly keys: readonly {readonly columnId: string; readonly order: "asc" | "desc"}[]}
  | {readonly kind: "session.sortTableColumnByColor"; readonly tableId: string; readonly columnId: string; readonly target: WorksheetColorTarget; readonly color?: string}
  | {readonly kind: "session.setTableColumnFilter"; readonly tableId: string; readonly columnId: string; readonly criterion: Immutable<WorksheetFilterCriterion> | null}
  | {readonly kind: "session.sortTableColumn"; readonly tableId: string; readonly columnId: string; readonly order: "asc" | "desc"};

/** Resolve identities and merge criteria at execution time, after earlier queued edits. */
export function prepareWorkbookTableFilterCommand(workbook: WorkbookSnapshot, intent: Immutable<WorkbookTableFilterCommand>):
  {readonly status: "prepared"; readonly command: WorkbookCommand} | CommandRejection {
  const table = Object.hasOwn(workbook.tables, intent.tableId) ? workbook.tables[intent.tableId] : undefined;
  if (intent.kind === "session.sortTableColumns") {
    if (!table) return {status: "rejected", code: "missingTableColumn", message: "The table no longer exists."};
    if (!Array.isArray(intent.keys) || !intent.keys.length || intent.keys.length > table.columns.length)
      return {status: "rejected", code: "invalidTableSort", message: "Choose at least one valid sort column."};
    const seen = new Set<string>(), keys = [];
    const left = normalizeBounds(table.range).topLeft.col;
    for (const key of intent.keys) {
      const index = table.columns.findIndex(column => column.id === key?.columnId);
      if (index < 0 || seen.has(key.columnId) || (key.order !== "asc" && key.order !== "desc"))
        return {status: "rejected", code: "invalidTableSort", message: "Sort columns must exist, be unique, and have a valid order."};
      seen.add(key.columnId); keys.push({kind: "value" as const, col: left + index, order: key.order});
    }
    return {status: "prepared", command: {kind: "table.sort", tableId: table.id, keys}};
  }
  const index = table?.columns.findIndex(column => column.id === intent.columnId) ?? -1;
  if (!table || index < 0) return {status: "rejected", code: "missingTableColumn", message: "The table column no longer exists."};
  const col = normalizeBounds(table.range).topLeft.col + index;
  if (intent.kind === "session.sortTableColumn") return {status: "prepared", command: {
    kind: "table.sort", tableId: table.id, keys: [{kind: "value", col, order: intent.order}]}};
  if (intent.kind === "session.sortTableColumnByColor") return {status: "prepared", command: {
    kind: "table.sort", tableId: table.id, keys: [{kind: "color", col, target: intent.target, ...(intent.color === undefined ? {} : {color: intent.color})}]}};
  if (intent.criterion === null && !table.filter?.criteria[col])
    return {status: "prepared", command: {kind: "workbook.batch", commands: []}};
  const criteria = {...table.filter?.criteria};
  if (intent.criterion === null) delete criteria[col]; else criteria[col] = intent.criterion;
  // Runtime owns and validates command input; legacy criterion types still
  // declare mutable nested arrays although dispatch never mutates them.
  return {status: "prepared", command: {kind: "filter.set", target: {kind: "table", sheetId: table.sheetId, tableId: table.id},
    criteria: criteria as Readonly<Record<number, WorksheetFilterCriterion>>}};
}

/** Header semantics only. Menu contents and geometry are separate consumers. */
export function getWorkbookTableFilterHeadersReadModel(snapshot: WorkbookSessionSnapshot) {
  return ownData(Object.values(snapshot.workbook.tables).flatMap(table => {
    const style = normalizeSpreadsheetTableStyleOptions(undefined, table.style);
    if (table.sheetId !== snapshot.activeSheetId || !table.hasHeaders || !style.showHeaderRow || !style.showFilterButtons) return [];
    const bounds = normalizeBounds(table.range), body = getSpreadsheetTableDataBodyBounds(table);
    const permissions = getWorkbookFilterPermissions(snapshot, table.sheetId, body ? {start: body.topLeft, end: body.bottomRight} : null);
    return table.columns.map((column, index) => {
      const col = bounds.topLeft.col + index;
      return {target: {kind: "table" as const, tableId: table.id, columnId: column.id}, id: JSON.stringify([table.id, column.id]), tableId: table.id, columnId: column.id, label: column.name,
        cell: {row: bounds.topLeft.row, col}, ...permissions, filtered: !!table.filter?.criteria[col],
        criterion: table.filter?.criteria[col] ?? null, sort: table.filter?.sort?.col === col ? table.filter.sort : null,
        clearCommand: {kind: "session.setTableColumnFilter" as const, tableId: table.id, columnId: column.id, criterion: null},
        sortOptions: (["asc", "desc"] as const).map(order => ({order,
          command: {kind: "session.sortTableColumn" as const, tableId: table.id, columnId: column.id, order}}))};
    });
  }));
}
