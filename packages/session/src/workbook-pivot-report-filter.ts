import type {CellRange} from "@msheet/core/types";
import {ownData} from "@msheet/core/owned-data";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {getWorkbookActivePivotReport, getWorkbookPivotEditorReadModel} from "./workbook-pivot-editor";
import {getWorkbookPivotItemFilterReadModel} from "./workbook-pivot-item-filter";

/** Report-filter identities and retained bounds; member reads happen on open. */
export function getWorkbookPivotReportFilterHeaders(snapshot: WorkbookSessionSnapshot, range: CellRange) {
  return ownData(snapshot.workbook.pivotReports().flatMap(report => {
    if (report.sheetId !== snapshot.activeSheetId || !report.range || report.range.start.row < range.start.row || report.range.start.row > range.end.row
      || report.range.end.col < range.start.col || report.range.start.col > range.end.col) return [];
    const editor = getWorkbookPivotEditorReadModel(snapshot, report.id);
    if (!editor) return [];
    return editor.report.definition.filters.flatMap(filter => filter.kind !== "items" ? [] : [{
      pivotId: report.id, filterId: filter.id, fieldId: filter.fieldId, range: report.range!,
      label: editor.fields.find(field => field.id === filter.fieldId)?.name ?? filter.fieldId,
      enabled: editor.enabled && !snapshot.formatPainter, filtered: filter.mode === "include" || filter.items.length > 0,
    }]);
  }));
}
export function getWorkbookPivotReportFilterMenu(snapshot: WorkbookSessionSnapshot, pivotId: string, filterId: string) {
  if (snapshot.editing || snapshot.formatPainter) return null;
  const editor = getWorkbookPivotEditorReadModel(snapshot, pivotId);
  return editor?.enabled && editor.sheetId === snapshot.activeSheetId ? getWorkbookPivotItemFilterReadModel(snapshot, pivotId, filterId) : null;
}

/** A captured menu survives equivalent snapshots and navigation within its report. */
export function isWorkbookPivotReportFilterSelectionCurrent(snapshot: WorkbookSessionSnapshot,
  opened: Pick<WorkbookSessionSnapshot, "activeSheetId" | "selection">, pivotId: string) {
  if (snapshot.activeSheetId !== opened.activeSheetId) return false;
  const before = opened.selection, after = snapshot.selection;
  const sameCell = (a: typeof before.activeCell, b: typeof before.activeCell) => a.row === b.row && a.col === b.col;
  const unchanged = sameCell(before.activeCell, after.activeCell) && before.ranges.length === after.ranges.length
    && before.ranges.every((range, index) => sameCell(range.start, after.ranges[index].start) && sameCell(range.end, after.ranges[index].end));
  return unchanged || getWorkbookActivePivotReport(snapshot)?.id === pivotId;
}
