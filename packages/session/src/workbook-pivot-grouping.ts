import {numberBackend, parseNumericInputWithSeparators} from "@msheet/core/numeric";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {ownData} from "@msheet/core/owned-data";
import {isSupportedPivotDateGroupingLevels, type PivotDateGroupingLevel} from "@msheet/pivot";
import type {WorkbookPivotEditorData} from "@msheet/workbook-runtime";
import {getWorkbookPivotAxisFields} from "./workbook-pivot-axis-fields";
export type WorkbookPivotGroupingEdit = {readonly kind: "date"; readonly levels: readonly PivotDateGroupingLevel[]}
  | {readonly kind: "numeric"; readonly start: string; readonly end: string; readonly step: string}
  | {readonly kind: "clearNumeric"};
export const WORKBOOK_PIVOT_DATE_GROUPINGS = [
  {key: "none", levels: []}, {key: "years", levels: ["year"]}, {key: "quarters", levels: ["quarter"]},
  {key: "months", levels: ["month"]}, {key: "days", levels: ["day"]},
  {key: "yearsQuarters", levels: ["year", "quarter"]}, {key: "yearsMonths", levels: ["year", "month"]},
  {key: "quartersMonths", levels: ["quarter", "month"]}, {key: "yearsQuartersMonths", levels: ["year", "quarter", "month"]},
  {key: "yearsMonthsDays", levels: ["year", "month", "day"]}, {key: "yearsQuartersMonthsDays", levels: ["year", "quarter", "month", "day"]},
] as const;
/** Group changes invalidate member identities; preserve only source-bound semantics. */
export function prepareWorkbookPivotGrouping(data: WorkbookPivotEditorData, fieldId: string, edit: WorkbookPivotGroupingEdit, settings: WorkbookSessionSnapshot["workbook"]["settings"]) {
  const reject = () => ({status: "rejected" as const, code: "invalidPivotGrouping", message: "Expected valid PivotTable grouping settings."});
  const definition = data.report.definition, field = data.retained?.sourceFields.find(field => field.id === fieldId);
  if (!field || ![...definition.rowFieldIds, ...definition.columnFieldIds].includes(fieldId) || !edit) return reject();
  let dateGroupings = definition.dateGroupings, numericGroupings = definition.numericGroupings, replacesManual = false;
  if (edit.kind === "date") {
    if (!Array.isArray(edit.levels) || (field.kind !== "date" && field.kind !== "date-time")
      || edit.levels.length > 0 && !isSupportedPivotDateGroupingLevels(edit.levels)) return reject();
    const current = definition.dateGroupings.find(rule => rule.fieldId === fieldId)?.levels ?? [];
    if (current.length === edit.levels.length && current.every((level, index) => level === edit.levels[index]))
      return {status: "prepared" as const, definition};
    dateGroupings = [...dateGroupings.filter(rule => rule.fieldId !== fieldId), ...(edit.levels.length ? [{fieldId, levels: edit.levels}] : [])];
    replacesManual = edit.levels.length > 0;
  } else if (edit.kind === "numeric" || edit.kind === "clearNumeric") {
    if (field.kind !== "number") return reject();
    const current = numericGroupings.find(rule => rule.fieldId === fieldId);
    if (edit.kind === "clearNumeric") {
      if (!current) return {status: "prepared" as const, definition};
      numericGroupings = numericGroupings.filter(rule => rule.fieldId !== fieldId);
    } else {
      const parse = (text: string) => typeof text === "string" && text.trim().length > 0 && text.length <= 256 ? parseNumericInputWithSeparators(text, settings) : null;
      const start = parse(edit.start), end = parse(edit.end), step = parse(edit.step);
      if (!start || !end || !step || numberBackend.compare(start, end) >= 0 || numberBackend.compare(step, numberBackend.fromNumber(0)) <= 0) return reject();
      if (current && numberBackend.equals(current.start, start) && numberBackend.equals(current.end, end) && numberBackend.equals(current.step, step))
        return {status: "prepared" as const, definition};
      numericGroupings = [...numericGroupings.filter(rule => rule.fieldId !== fieldId), {fieldId, start, end, step}];
      replacesManual = true;
    }
  } else return reject();
  return {status: "prepared" as const, definition: ownData({...clearWorkbookPivotGroupingFeatures(data, fieldId), dateGroupings, numericGroupings,
    manualGroupings: replacesManual ? definition.manualGroupings.filter(rule => rule.fieldId !== fieldId) : definition.manualGroupings})};
}
export function clearWorkbookPivotGroupingFeatures(data: WorkbookPivotEditorData, fieldId: string) {
  const definition = data.report.definition;
  const related = new Set([fieldId, ...getWorkbookPivotAxisFields(data).filter(field => field.sourceFieldId === fieldId).map(field => field.id)]);
  return ownData({...definition,
    filters: definition.filters.filter(filter => filter.kind === "items" || filter.kind === "slicerItems" || !related.has(filter.fieldId)),
    sort: definition.sort.filter(rule => !related.has(rule.fieldId)),
    subtotals: definition.subtotals.filter(rule => !related.has(rule.fieldId)),
    showItemsWithNoDataFieldIds: definition.showItemsWithNoDataFieldIds.filter(id => !related.has(id)),
    measures: definition.measures.map(measure => {
      const calculation = measure.valueCalculation;
      if (!calculation || !("baseFieldId" in calculation) || !related.has(calculation.baseFieldId)) return measure;
      if ("baseItem" in calculation && calculation.baseItem.kind === "item" && calculation.baseFieldId !== fieldId) {
        const {valueCalculation: _calculation, ...rest} = measure; return rest;
      }
      return {...measure, valueCalculation: {...calculation, baseFieldId: fieldId}};
    }),
    collapsedRowMemberIds: definition.rowFieldIds.includes(fieldId) ? [] : definition.collapsedRowMemberIds,
    collapsedColumnMemberIds: definition.columnFieldIds.includes(fieldId) ? [] : definition.collapsedColumnMemberIds,
  });
}
