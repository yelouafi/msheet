import type {CellRange} from "@msheet/core/types";
import {ownData} from "@msheet/core/owned-data";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {getWorkbookPivotEditorReadModel} from "./workbook-pivot-editor";
import {getWorkbookPivotAxisFilterReadModel} from "./workbook-pivot-axis-filter";
import {getWorkbookPivotAxisPresentationReadModel} from "./workbook-pivot-axis-presentation";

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

export function getWorkbookPivotFieldMenuReadModel(snapshot: WorkbookSessionSnapshot, pivotId: string, fieldId: string) {
  if (snapshot.editing || snapshot.formatPainter) return null;
  const editor = getWorkbookPivotEditorReadModel(snapshot, pivotId);
  if (!editor?.enabled || editor.sheetId !== snapshot.activeSheetId) return null;
  const filter = getWorkbookPivotAxisFilterReadModel(snapshot, pivotId, fieldId);
  const presentation = getWorkbookPivotAxisPresentationReadModel(snapshot, pivotId, fieldId);
  return filter && presentation ? ownData({filter, sort: presentation.sort}) : null;
}
