import type {WorkbookSessionSnapshot} from "./workbook-session";
import {ownData} from "@msheet/core/owned-data";
import type {PivotSortRule, PivotSubtotalMode} from "@msheet/core/pivot-definition";
import type {WorkbookPivotEditorData} from "@msheet/workbook-runtime";
import {getWorkbookPivotAxisFields} from "./workbook-pivot-axis-fields";
import {getWorkbookPivotEditorReadModel, type WorkbookPivotEditorCommand} from "./workbook-pivot-editor";
export type WorkbookPivotAxisPresentationEdit = {readonly kind: "sort"; readonly rule: Omit<PivotSortRule, "fieldId"> | null}
  | {readonly kind: "subtotal"; readonly mode: PivotSubtotalMode}
  | {readonly kind: "showItemsWithNoData"; readonly show: boolean};
type Target = {pivotId: string; sheetId: string; expectedRevision: number};
/** Authored grouped sort targets the innermost level; subtotals target the outermost. */
function ruleField(fields: ReturnType<typeof getWorkbookPivotAxisFields>, fieldId: string, kind: "sort" | "subtotal") {
  if (fields.some(field => field.id === fieldId)) return fieldId;
  const grouped = fields.filter(field => field.sourceFieldId === fieldId);
  return (kind === "sort" ? grouped.at(-1) : grouped[0])?.id;
}
function derive(data: WorkbookPivotEditorData, target: Target, enabled: boolean, fieldId: string) {
  const fields = getWorkbookPivotAxisFields(data), field = fields.find(field => field.id === fieldId);
  if (!field) return null;
  const command = (edit: WorkbookPivotAxisPresentationEdit): WorkbookPivotEditorCommand | null => enabled ? {
    ...target, kind: "session.editPivotAxisPresentation", fieldId: field.id, edit,
  } : null;
  const current = data.report.definition.sort.find(rule => ruleField(fields, rule.fieldId, "sort") === field.id);
  const subtotal = data.report.definition.subtotals.find(rule => ruleField(fields, rule.fieldId, "subtotal") === field.id)?.mode ?? "none";
  const showItemsWithNoData = data.report.definition.showItemsWithNoDataFieldIds.some(id => id === field.id || id === field.sourceFieldId);
  const sortOptions = [
    {key: "source", kind: "source" as const, measure: "", command: command({kind: "sort", rule: null})},
    ...(["ascending", "descending"] as const).map(direction => ({key: `label:${direction}`, kind: direction === "ascending" ? "labelAscending" as const : "labelDescending" as const,
      measure: "", command: command({kind: "sort", rule: {direction, by: {kind: "label"}}})})),
    ...data.report.definition.measures.flatMap(measure => (["ascending", "descending"] as const).map(direction => ({key: JSON.stringify([measure.id, direction]),
      kind: direction === "ascending" ? "valueAscending" as const : "valueDescending" as const, measure: measure.caption,
      command: command({kind: "sort", rule: {direction, by: {kind: "value", measureId: measure.id}}})}))),
  ];
  return ownData({...field, showItemsWithNoData: {checked: showItemsWithNoData, command: command({kind: "showItemsWithNoData", show: !showItemsWithNoData})}, sort: {selectedKey: !current ? "source" : current.by.kind === "label" ? `label:${current.direction}` : JSON.stringify([current.by.measureId, current.direction]), options: sortOptions},
    subtotal: {mode: subtotal, options: (["none", "automatic"] as const).map(mode => ({mode, command: command({kind: "subtotal", mode})}))}});
}
export function prepareWorkbookPivotAxisPresentation(data: WorkbookPivotEditorData, fieldId: string, edit: WorkbookPivotAxisPresentationEdit) {
  const rejected = () => ({status: "rejected" as const, code: "invalidPivotAxisPresentation", message: "Expected valid PivotTable axis presentation settings."});
  const fields = getWorkbookPivotAxisFields(data);
  if (!fields.some(field => field.id === fieldId) || !edit) return rejected();
  const definition = data.report.definition;
  if (edit.kind === "showItemsWithNoData") {
    if (typeof edit.show !== "boolean") return rejected();
    const field = fields.find(field => field.id === fieldId)!;
    const ids = definition.showItemsWithNoDataFieldIds.flatMap(id => id === fieldId ? []
      : id === field.sourceFieldId ? fields.filter(item => item.sourceFieldId === id && item.id !== fieldId).map(item => item.id) : [id]);
    if (edit.show) ids.push(fieldId);
    return {status: "prepared" as const, definition: ownData({...definition, showItemsWithNoDataFieldIds: [...new Set(ids)]})};
  }
  if (edit.kind === "sort") {
    const rule = edit.rule;
    if (rule !== null && (!rule || !["ascending", "descending"].includes(rule.direction) || !rule.by
      || rule.by.kind !== "label" && (rule.by.kind !== "value" || !definition.measures.map(measure => measure.id).includes(rule.by.measureId)))) return rejected();
    const sort = definition.sort.filter(rule => ruleField(fields, rule.fieldId, "sort") !== fieldId);
    if (rule) sort.push({fieldId, direction: rule.direction, by: rule.by.kind === "label" ? {kind: "label"} : {kind: "value", measureId: rule.by.measureId}});
    return {status: "prepared" as const, definition: ownData({...definition, sort})};
  }
  if (edit.kind !== "subtotal" || !["none", "automatic"].includes(edit.mode)) return rejected();
  const subtotals = definition.subtotals.filter(rule => ruleField(fields, rule.fieldId, "subtotal") !== fieldId);
  if (edit.mode !== "none") subtotals.push({fieldId, mode: edit.mode});
  return {status: "prepared" as const, definition: ownData({...definition, subtotals})};
}

const cache = new WeakMap<WorkbookSessionSnapshot, Map<string, ReturnType<typeof derive>>>();
/** Build measure choices only for opened axis controls. */
export function getWorkbookPivotAxisPresentationReadModel(snapshot: WorkbookSessionSnapshot, pivotId: string, fieldId: string) {
  let models = cache.get(snapshot); if (!models) {models = new Map(); cache.set(snapshot, models);}
  const key = JSON.stringify([pivotId, fieldId]);
  if (!models.has(key)) {
    const model = getWorkbookPivotEditorReadModel(snapshot, pivotId);
    models.set(key, model ? derive(model, {pivotId, sheetId: model.sheetId, expectedRevision: model.expectedRevision}, model.enabled, fieldId) : null);
  }
  return models.get(key) ?? null;
}
