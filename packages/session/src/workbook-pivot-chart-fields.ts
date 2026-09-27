import {ownData} from "@msheet/core/owned-data";
import type {WorkbookSessionSnapshot} from "./workbook-session";
export interface WorkbookOpenPivotChartReportCommand {
  readonly kind: "session.openPivotChartReport";
  readonly objectId: string;
  readonly sheetId: string;
  readonly pivotId: string;
  readonly expectedRevision: number;
}
function derive(snapshot: WorkbookSessionSnapshot, objectId: string) {
  const workbook = snapshot.workbook, object = workbook.object(objectId);
  if (object?.kind !== "chart" || !object.chart?.pivotChart || object.chart.source?.kind !== "pivotTableResult") return null;
  const data = workbook.pivotEditor(object.chart.source.pivotTableId);
  if (!data) return null;
  const {report} = data, definition = report.definition;
  const fieldNames = new Map([...(data.retained?.sourceFields ?? []), ...(data.retained?.fields ?? [])].map(field => [field.id, field.name]));
  const filtered = new Set(definition.filters.map(filter => filter.fieldId));
  const command: WorkbookOpenPivotChartReportCommand | null = !snapshot.editing && object.sheetId === snapshot.activeSheetId
    && workbook.sheets.some(sheet => sheet.id === report.sheetId && sheet.visibility === "visible")
    ? {kind: "session.openPivotChartReport", objectId, sheetId: object.sheetId, pivotId: report.id, expectedRevision: workbook.revision} : null;
  const field = (area: "filters" | "axis" | "legend", fieldId: string, index: number) => ({id: `${area}:${index}:${fieldId}`, area,
    label: fieldNames.get(fieldId) ?? fieldId, isFiltered: filtered.has(fieldId), command});
  return ownData({pivotTableName: report.name, fields: [
    ...definition.filters.filter(filter => filter.kind === "items").map((filter, index) => field("filters", filter.fieldId, index)),
    ...definition.rowFieldIds.map((id, index) => field("axis", id, index)),
    ...definition.columnFieldIds.map((id, index) => field("legend", id, index)),
    ...definition.measures.map((measure, index) => ({id: `values:${index}:${measure.id}`, area: "values" as const, label: measure.caption, isFiltered: false, command}))]});
}
const cache = new WeakMap<WorkbookSessionSnapshot, Map<string, ReturnType<typeof derive>>>();
export function getWorkbookPivotChartFieldsReadModel(snapshot: WorkbookSessionSnapshot, objectId: string) {
  let models = cache.get(snapshot); if (!models) {models = new Map(); cache.set(snapshot, models);}
  if (!models.has(objectId)) models.set(objectId, derive(snapshot, objectId));
  return models.get(objectId) ?? null;
}
export function resolveWorkbookPivotChartReport(snapshot: WorkbookSessionSnapshot, command: WorkbookOpenPivotChartReportCommand) {
  const workbook = snapshot.workbook, object = workbook.object(command.objectId);
  if (snapshot.editing || snapshot.activeSheetId !== command.sheetId || object?.kind !== "chart" || object.sheetId !== command.sheetId
    || !object.chart?.pivotChart || object.chart.source?.kind !== "pivotTableResult" || object.chart.source.pivotTableId !== command.pivotId) return null;
  const report = workbook.pivotReports().find(report => report.id === command.pivotId);
  return report && workbook.sheets.some(sheet => sheet.id === report.sheetId && sheet.visibility === "visible")
    ? {sheetId: report.sheetId, anchor: report.anchor} : null;
}

export type WorkbookPivotChartFieldsReadModel = NonNullable<ReturnType<typeof getWorkbookPivotChartFieldsReadModel>>;
