import {
  getPivotDateGroupingFieldId,
  getPivotNumericGroupingFieldId,
  getPivotManualGroupingFieldId,
} from "@msheet/pivot";
import type {WorkbookPivotEditorData} from "@msheet/workbook-runtime";
export function getWorkbookPivotAxisFields(data: WorkbookPivotEditorData) {
  const definition = data.report.definition, names = new Map(data.retained?.fields.map(field => [field.id, field.name]));
  return [...definition.rowFieldIds, ...definition.columnFieldIds].flatMap(sourceFieldId => {
    const date = definition.dateGroupings.find(rule => rule.fieldId === sourceFieldId);
    const ids = date ? date.levels.map(level => getPivotDateGroupingFieldId(sourceFieldId, level))
      : definition.numericGroupings.some(rule => rule.fieldId === sourceFieldId) ? [getPivotNumericGroupingFieldId(sourceFieldId)]
      : definition.manualGroupings.some(rule => rule.fieldId === sourceFieldId) ? [getPivotManualGroupingFieldId(sourceFieldId)] : [sourceFieldId];
    return ids.map(id => ({id, sourceFieldId, label: names.get(id) ?? id}));
  });
}
