import {ownData} from "@msheet/core/owned-data";
import {normalizeDocumentColor} from "@msheet/core/document-colors";
import {getChartCategoryColor} from "@msheet/charts";
import {chartCategoryLineOrientation} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";
export interface WorkbookChartCategoryColorCommand {
  readonly kind: "session.setChartCategoryColor";
  readonly sheetId: string;
  readonly objectId: string;
  readonly expectedRevision: number;
  readonly categoryIndex: number;
  readonly color: string | null;
}
function derive(snapshot: WorkbookSessionSnapshot, objectId: string) {
  const workbook = snapshot.workbook, object = workbook.object(objectId);
  if (object?.kind !== "chart") return null;
  const chart = object.chart ?? {}, target = {objectId, sheetId: object.sheetId, expectedRevision: workbook.revision};
  const circular = chart.type === "pie" || chart.type === "doughnut";
  const protection = workbook.sheet(object.sheetId).protection;
  const enabled = circular && !snapshot.editing && workbook.sheets.some(sheet => sheet.id === object.sheetId && sheet.visibility === "visible")
    && (!protection || protection.permissions.editObjects);
  try {
    const data = circular ? workbook.chartData(objectId, "unfiltered") : null;
    const canEdit = enabled && Boolean(data?.categories.length);
    // Positions follow the workbook's resolution of each category's style entry.
    const styles = (data?.categories ?? []).map(category => category.presentationIndex === undefined ? undefined : chart.categoryStyles?.[category.presentationIndex]);
    const palette = chart.style?.palette ? [...chart.style.palette] : undefined;
    const items = (data?.categories ?? []).map((category, position) => ({index: category.index, name: category.text,
      color: styles[position]?.color ?? styles[position]?.fill?.color ?? getChartCategoryColor(undefined, category.index, palette),
      resetColorCommand: canEdit ? {...target, kind: "session.setChartCategoryColor" as const, categoryIndex: category.index, color: null} : null}));
    return ownData({...target, enabled: canEdit, items, readError: null});
  } catch (error) {
    return ownData({...target, enabled: false, items: [], readError: error instanceof Error ? error.message : String(error)});
  }
}
const cache = new WeakMap<WorkbookSessionSnapshot, Map<string, ReturnType<typeof derive>>>();
/** Category indexes retain raw source positions, including currently hidden slices. */
export function getWorkbookChartCategoryReadModel(snapshot: WorkbookSessionSnapshot, objectId: string) {
  let models = cache.get(snapshot);
  if (!models) {models = new Map(); cache.set(snapshot, models);}
  if (!models.has(objectId)) models.set(objectId, derive(snapshot, objectId));
  return models.get(objectId)!;
}
export type WorkbookChartCategoryReadModel = NonNullable<ReturnType<typeof getWorkbookChartCategoryReadModel>>;
export function prepareWorkbookChartCategoryColor(workbook: WorkbookSessionSnapshot["workbook"], command: WorkbookChartCategoryColorCommand) {
  const rejected = (message: string) => ({status: "rejected" as const, code: "invalidChartCategory", message});
  const object = workbook.object(command.objectId), color = command.color === null ? null
    : typeof command.color === "string" ? normalizeDocumentColor(command.color) : undefined;
  if (object?.kind !== "chart" || object.sheetId !== command.sheetId
    || !workbook.sheets.some(sheet => sheet.id === object.sheetId && sheet.visibility === "visible")) return rejected("The chart is no longer available.");
  const chart = object.chart ?? {};
  if (chart.type !== "pie" && chart.type !== "doughnut") return rejected("Category colors require a Pie or Doughnut chart.");
  if (!Number.isSafeInteger(command.categoryIndex) || command.categoryIndex < 0 || command.color !== null && !color)
    return rejected("Expected a valid category index and color.");
  const data = workbook.chartData(object.id, "unfiltered"), category = data?.categories.find(category => category.index === command.categoryIndex);
  if (!data || !category) return rejected("The chart category is no longer available.");
  let categoryStyles: Record<string, unknown>[];
  if (chartCategoryLineOrientation(chart)) {
    // Line-keyed charts edit the resolved entry, or add one on the category's line.
    const sourceLine = category.presentationIndex === undefined ? category.sourceLine : undefined;
    if (category.presentationIndex === undefined && !sourceLine) return rejected("The chart category has no cells to style.");
    categoryStyles = (chart.categoryStyles ?? []).map(style => ({...style}));
    const index = category.presentationIndex ?? categoryStyles.push({sourceLine}) - 1;
    const {color: _color, ...rest} = categoryStyles[index];
    categoryStyles[index] = {...rest, ...(color ? {color} : {})};
    categoryStyles = categoryStyles.filter(style => Object.keys(style).some(key => key !== "sourceLine"));
  } else {
    categoryStyles = Array.from({length: Math.max(chart.categoryStyles?.length ?? 0, command.categoryIndex + 1)}, (_, index) => ({...chart.categoryStyles?.[index]}));
    const {color: _color, ...rest} = categoryStyles[command.categoryIndex];
    categoryStyles[command.categoryIndex] = {...rest, ...(color ? {color} : {})};
    while (categoryStyles.length && Object.keys(categoryStyles[categoryStyles.length - 1]).length === 0) categoryStyles.pop();
  }
  const {categoryStyles: _old, ...spec} = chart;
  return ownData({status: "prepared" as const, command: {kind: "chart.update" as const, objectId: object.id,
    definition: {sheetId: object.sheetId, name: object.name, zIndex: object.zIndex, anchor: object.anchor, chart: {...spec, ...(categoryStyles.length ? {categoryStyles} : {})}}}});
}
