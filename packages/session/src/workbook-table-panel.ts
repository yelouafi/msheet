import {ownData} from "@msheet/core/owned-data";
import {normalizeBounds} from "@msheet/core/bounds";
import {coordToLabel} from "@msheet/core/cell-address";
import {resolveWorkbookReferenceInput} from "./workbook-reference-input";
import type {WorkbookTableResizeCommand} from "./workbook-table-resize";
import {formatCellRange} from "./conditional-format-ranges";
import {getWorkbookTableStyleOptions} from "./workbook-toolbar-table";
import type {WorkbookSessionSnapshot} from "./workbook-session";

/**
 * The table design panel's model for the table it was opened on (its durable id), independent of the selection:
 * null once the table is gone (converted to a range, deleted, or removed by undo). Edits are disabled on a protected
 * sheet. Commands are plain descriptors; a rename is `{kind: "table.rename", tableId, name}`.
 */
export function getWorkbookTablePanelReadModel(snapshot: WorkbookSessionSnapshot, tableId: string) {
  const tables = snapshot.workbook.tables;
  const table = Object.hasOwn(tables, tableId) ? tables[tableId] : undefined;
  const sheet = table && snapshot.workbook.sheets.find(candidate => candidate.id === table.sheetId);
  if (!table || !sheet) return null;
  const enabled = !snapshot.workbook.sheet(table.sheetId).protection;
  return ownData({
    tableId, name: table.name, sheetId: table.sheetId, sheetName: sheet.name, rangeText: formatCellRange(table.range), enabled,
    styleOptions: getWorkbookTableStyleOptions(table, enabled),
    columns: table.columns.map(column => ({id: column.id, name: column.name})),
    convertToRangeCommand: enabled ? {kind: "table.convertToRange" as const, tableId, hiddenHeaderPolicy: "reveal" as const} : null,
  });
}

export type WorkbookTablePanelResizeResult =
  | {readonly ok: true; readonly command: WorkbookTableResizeCommand}
  /** `invalidReference`: not one range on the table's sheet. */
  | {readonly ok: false; readonly code: "invalidReference" | "wholeAxisUnsupported"}
  /** The range starts elsewhere: the table keeps its top-left cell (`start`). */
  | {readonly ok: false; readonly code: "movedStart"; readonly start: string};

/**
 * The table design panel's Resize (Excel's Resize Table): the new range typed or picked for the table, resolved on
 * the table's sheet. The table keeps its top-left cell, so only the range's end moves; the command checks the size.
 */
export function resolveWorkbookTablePanelResize(snapshot: WorkbookSessionSnapshot, tableId: string, reference: string): WorkbookTablePanelResizeResult {
  const workbook = snapshot.workbook;
  const table = Object.hasOwn(workbook.tables, tableId) ? workbook.tables[tableId] : undefined;
  if (!table) return {ok: false, code: "invalidReference"};
  const resolved = resolveWorkbookReferenceInput(workbook, table.sheetId, reference);
  if (!resolved.ok || resolved.sheetId !== table.sheetId) return {ok: false, code: "invalidReference"};
  if (resolved.whole) return {ok: false, code: "wholeAxisUnsupported"};
  const start = normalizeBounds(table.range).topLeft;
  if (resolved.range.start.row !== start.row || resolved.range.start.col !== start.col) return {ok: false, code: "movedStart", start: coordToLabel(start)};
  return ownData({ok: true, command: {kind: "session.resizeTable", tableId, expectedRevision: workbook.revision, end: resolved.range.end}});
}
