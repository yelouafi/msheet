import type {CellRange} from "@msheet/core/types";
import {ownData} from "@msheet/core/owned-data";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {getWorkbookPivotEditorReadModel} from "./workbook-pivot-editor";
import {getWorkbookPivotAxisFilterReadModel} from "./workbook-pivot-axis-filter";
import {getWorkbookPivotAxisPresentationReadModel} from "./workbook-pivot-axis-presentation";
import {isWorkbookAxisIndexHidden} from "./workbook-axis-visibility";

/** Header state does not enumerate members. The menu reads members only on open. */
export function getWorkbookPivotFieldHeaderReadModels(snapshot: WorkbookSessionSnapshot, range: CellRange) {
  return ownData(snapshot.workbook.pivotFieldHeaders(snapshot.activeSheetId, range).flatMap(header => {
    const editor = getWorkbookPivotEditorReadModel(snapshot, header.pivotId);
    if (!editor) return [];
    const fields = header.fieldIds.flatMap(id => editor.axisFields.filter(field => field.id === id));
    if (!fields.length) return [];
    const filters = editor.retained?.effectiveFilters ?? editor.report.definition.filters;
    return [{...header, fields, enabled: editor.enabled && !snapshot.formatPainter,
      filtered: filters.some(filter => header.fieldIds.includes(filter.fieldId)
        && (filter.kind === "axisItems" || filter.kind === "items" || filter.kind === "slicerItems"
          ? filter.mode === "include" || filter.items.length > 0 : true)),
      sorted: editor.report.definition.sort.some(rule => fields.some(field => field.id === rule.fieldId || field.sourceFieldId === rule.fieldId))}];
  }));
}

/**
 * Where the grid edits a field's filter, for the field list's link to it: the header cell whose field menu lists the
 * row or column field (`menuFieldId` is that menu's field), or the report-filter cell of a Filters item. Null for Values
 * items and for a field the report does not show. `hidden` names the axis ("row" or "column") when that cell is out of
 * view (hidden, filtered out or in a collapsed group), so the grid draws no menu button for it.
 */
export function getWorkbookPivotFieldMenuLocation(snapshot: WorkbookSessionSnapshot, pivotId: string, area: "rows" | "columns" | "filters" | "values", itemId: string) {
  const editor = getWorkbookPivotEditorReadModel(snapshot, pivotId), range = editor?.retained?.range;
  if (!editor?.enabled || !range || area === "values") return null;
  const sheetId = editor.sheetId, sheet = snapshot.workbook.sheet(sheetId);
  const located = (cell: {row: number; col: number}, menuFieldId: string | null, filterId: string | null) => ownData({sheetId, cell, pivotId, menuFieldId, filterId,
    hidden: isWorkbookAxisIndexHidden(sheet, "row", cell.row) ? "row" as const : isWorkbookAxisIndexHidden(sheet, "column", cell.col) ? "column" as const : null});
  if (area === "filters") return editor.report.definition.filters.some(filter => filter.kind === "items" && filter.id === itemId)
    ? located({row: range.start.row, col: range.end.col}, null, itemId) : null;
  const ids = new Set(editor.axisFields.filter(field => field.sourceFieldId === itemId).map(field => field.id));
  const header = snapshot.workbook.pivotFieldHeaders(sheetId, range).find(header => header.pivotId === pivotId && header.fieldIds.some(id => ids.has(id)));
  return header ? located({row: header.row, col: header.col}, header.fieldIds.find(id => ids.has(id))!, null) : null;
}

export function getWorkbookPivotFieldMenuReadModel(snapshot: WorkbookSessionSnapshot, pivotId: string, fieldId: string) {
  if (snapshot.editing || snapshot.formatPainter) return null;
  const editor = getWorkbookPivotEditorReadModel(snapshot, pivotId);
  if (!editor?.enabled || editor.sheetId !== snapshot.activeSheetId) return null;
  const filter = getWorkbookPivotAxisFilterReadModel(snapshot, pivotId, fieldId);
  const presentation = getWorkbookPivotAxisPresentationReadModel(snapshot, pivotId, fieldId);
  return filter && presentation ? ownData({filter, sort: presentation.sort}) : null;
}
