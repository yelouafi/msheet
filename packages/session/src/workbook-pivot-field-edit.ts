import {ownData} from "@msheet/core/owned-data";
import {
  getPivotDateGroupingFieldId,
  getPivotNumericGroupingFieldId,
  getPivotManualGroupingFieldId,
} from "@msheet/pivot";
import type {WorkbookPivotEditorData} from "@msheet/workbook-runtime";
export type WorkbookPivotFieldArea = "rows" | "columns" | "values" | "filters";
export type WorkbookPivotFieldEdit =
  | {readonly kind: "add"; readonly fieldId: string; readonly area: WorkbookPivotFieldArea; readonly toIndex?: number}
  | {readonly kind: "move"; readonly itemId: string; readonly fromArea: WorkbookPivotFieldArea; readonly toArea: WorkbookPivotFieldArea; readonly toIndex?: number}
  | {readonly kind: "remove"; readonly itemId: string; readonly area: WorkbookPivotFieldArea}
  /** The field list checkbox: "check" places an unplaced field by type (numbers in Values as Sum, other fields in Rows);
   * "uncheck" removes a placed field from every area, with the filter criteria bound to it. */
  | {readonly kind: "check"; readonly fieldId: string}
  | {readonly kind: "uncheck"; readonly fieldId: string};
type Definition = WorkbookPivotEditorData["report"]["definition"];
const areas: readonly WorkbookPivotFieldArea[] = ["rows", "columns", "values", "filters"];
export function getWorkbookPivotFieldItems(definition: Definition, area: WorkbookPivotFieldArea) {
  return area === "rows" ? definition.rowFieldIds.map(id => ({id, fieldId: id}))
    : area === "columns" ? definition.columnFieldIds.map(id => ({id, fieldId: id}))
    : area === "values" ? definition.measures.map(item => ({id: item.id, fieldId: item.sourceFieldId}))
    : definition.filters.flatMap(item => item.kind === "items" ? [{id: item.id, fieldId: item.fieldId}] : []);
}
/** Checked in the field list: the field is in Rows, Columns, Values or Filters. */
export function isWorkbookPivotFieldPlaced(definition: Definition, fieldId: string) {
  return areas.some(area => getWorkbookPivotFieldItems(definition, area).some(item => item.fieldId === fieldId));
}
export function canAddWorkbookPivotField(definition: Definition, fieldId: string, area: WorkbookPivotFieldArea) {
  return area === "values" || (area === "filters" ? !getWorkbookPivotFieldItems(definition, "filters").some(item => item.fieldId === fieldId)
    : !definition.rowFieldIds.includes(fieldId) && !definition.columnFieldIds.includes(fieldId));
}

/** Preserve features still bound to an axis/measure; remove only orphaned rules. */
function prune(definition: Definition): Definition {
  const authored = new Set([...definition.rowFieldIds, ...definition.columnFieldIds]);
  const valid = new Set(authored);
  for (const id of authored) {
    const date = definition.dateGroupings.find(rule => rule.fieldId === id);
    if (date) for (const level of date.levels) valid.add(getPivotDateGroupingFieldId(id, level));
    else if (definition.numericGroupings.some(rule => rule.fieldId === id)) valid.add(getPivotNumericGroupingFieldId(id));
    else if (definition.manualGroupings.some(rule => rule.fieldId === id)) valid.add(getPivotManualGroupingFieldId(id));
  }
  const measures = new Set(definition.measures.map(item => item.id));
  return {...definition,
    dateGroupings: definition.dateGroupings.filter(rule => authored.has(rule.fieldId)),
    numericGroupings: definition.numericGroupings.filter(rule => authored.has(rule.fieldId)),
    manualGroupings: definition.manualGroupings.filter(rule => authored.has(rule.fieldId)),
    subtotals: definition.subtotals.filter(rule => valid.has(rule.fieldId)),
    showItemsWithNoDataFieldIds: definition.showItemsWithNoDataFieldIds.filter(id => valid.has(id)),
    sort: definition.sort.filter(rule => valid.has(rule.fieldId) && (rule.by.kind === "label" || measures.has(rule.by.measureId))),
    measures: definition.measures.map(measure => {
      const calculation = measure.valueCalculation;
      if (!calculation || !("baseFieldId" in calculation) || valid.has(calculation.baseFieldId)) return measure;
      const {valueCalculation: _calculation, ...rest} = measure; return rest;
    }),
    filters: definition.filters.filter(filter => filter.kind === "items" || filter.kind === "slicerItems"
      || valid.has(filter.fieldId) && (filter.kind === "axisItems" || filter.kind === "label" || measures.has(filter.measureId))),
  };
}

export function prepareWorkbookPivotFieldEdit(data: WorkbookPivotEditorData, edit: WorkbookPivotFieldEdit) {
  const reject = (message: string) => ({status: "rejected" as const, code: "invalidPivotField", message});
  if (edit?.kind === "check" || edit?.kind === "uncheck") {
    const definition = data.report.definition, field = data.retained?.sourceFields.find(field => field.id === edit.fieldId);
    if (!field || isWorkbookPivotFieldPlaced(definition, field.id) !== (edit.kind === "uncheck")) return reject("The PivotTable field list changed.");
    if (edit.kind === "check") return prepareWorkbookPivotFieldEdit(data, {kind: "add", fieldId: field.id, area: field.kind === "number" ? "values" : "rows"});
    return {status: "prepared" as const, definition: ownData(prune({...definition,
      rowFieldIds: definition.rowFieldIds.filter(id => id !== field.id), columnFieldIds: definition.columnFieldIds.filter(id => id !== field.id),
      measures: definition.measures.filter(item => item.sourceFieldId !== field.id),
      filters: definition.filters.filter(item => item.kind !== "items" || item.fieldId !== field.id)}))};
  }
  if (!edit || !["add", "move", "remove"].includes(edit.kind)) return reject("Unknown PivotTable field operation.");
  const from = edit.kind === "move" ? edit.fromArea : edit.area, to = edit.kind === "move" ? edit.toArea : edit.area;
  if (!areas.includes(from) || !areas.includes(to)) return reject("Unknown PivotTable field area.");
  if (edit.kind !== "remove" && edit.toIndex !== undefined && (!Number.isSafeInteger(edit.toIndex) || edit.toIndex < 0))
    return reject("Expected a nonnegative field position.");
  let definition = data.report.definition;
  const location = edit.kind === "add" ? null : getWorkbookPivotFieldItems(definition, from).find(item => item.id === edit.itemId);
  if (edit.kind !== "add" && !location) return reject("The PivotTable field item no longer exists.");
  const fieldId = edit.kind === "add" ? edit.fieldId : location!.fieldId;
  const field = data.retained?.sourceFields.find(field => field.id === fieldId)
    ?? (edit.kind === "move" ? data.retained?.fields.find(field => field.id === fieldId) : undefined);
  if (edit.kind !== "remove" && !field) return reject("The PivotTable field is unavailable in the retained source schema.");
  const remove = () => {
    definition = from === "rows" ? {...definition, rowFieldIds: definition.rowFieldIds.filter(id => id !== location!.id)}
      : from === "columns" ? {...definition, columnFieldIds: definition.columnFieldIds.filter(id => id !== location!.id)}
      : from === "values" ? {...definition, measures: definition.measures.filter(item => item.id !== location!.id)}
      : {...definition, filters: definition.filters.filter(item => item.id !== location!.id)};
  };
  if (edit.kind === "remove") {remove(); return {status: "prepared" as const, definition: ownData(prune(definition))};}
  const insert = <T>(items: readonly T[], item: T) => {
    const result = [...items]; result.splice(Math.min(edit.toIndex ?? items.length, items.length), 0, item); return result;
  };
  if (edit.kind === "move" && from === to) {
    if (edit.toIndex === undefined) return {status: "prepared" as const, definition};
    const original = definition;
    remove();
    definition = to === "rows" ? {...definition, rowFieldIds: insert(definition.rowFieldIds, location!.id)}
      : to === "columns" ? {...definition, columnFieldIds: insert(definition.columnFieldIds, location!.id)}
      : to === "values" ? {...definition, measures: insert(definition.measures, original.measures.find(item => item.id === location!.id)!)}
      : {...definition, filters: [...insert(definition.filters.filter(item => item.kind === "items"), original.filters.find(item => item.id === location!.id)!),
        ...original.filters.filter(item => item.kind !== "items")]};
    return {status: "prepared" as const, definition: ownData(definition)};
  }
  if (edit.kind === "move") remove();
  if (!canAddWorkbookPivotField(definition, fieldId, to)) return reject("This field already occupies that PivotTable area.");
  const nextId = (prefix: string, ids: readonly string[]) => {
    const existing = new Set(ids); let index = 1; while (existing.has(`${prefix}:${index}`)) index++; return `${prefix}:${index}`;
  };
  if (to === "rows") definition = {...definition, rowFieldIds: insert(definition.rowFieldIds, fieldId)};
  else if (to === "columns") definition = {...definition, columnFieldIds: insert(definition.columnFieldIds, fieldId)};
  else if (to === "filters") {
    const item = {kind: "items" as const, id: nextId(`${data.report.id}:filter`, definition.filters.map(item => item.id)), fieldId, mode: "exclude" as const, items: []};
    definition = {...definition, filters: [...insert(definition.filters.filter(item => item.kind === "items"), item),
      ...definition.filters.filter(item => item.kind !== "items")]};
  } else {
    const numeric = field!.kind === "number";
    const summarizeBy = numeric ? "sum" as const : "count" as const;
    const base = `${numeric ? "Sum" : "Count"} of ${field!.name}`, used = new Set(definition.measures.map(item => item.caption.trim().toLowerCase()));
    let caption = base, index = 2; while (used.has(caption.trim().toLowerCase())) caption = `${base}${index++}`;
    definition = {...definition, measures: insert(definition.measures, {id: nextId(`${data.report.sourceId}:measure`, definition.measures.map(item => item.id)),
      sourceFieldId: fieldId, caption, summarizeBy})};
  }
  return {status: "prepared" as const, definition: ownData(edit.kind === "move" ? prune(definition) : definition)};
}
