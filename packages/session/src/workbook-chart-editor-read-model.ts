import {ownData} from "@msheet/core/owned-data";
import {DEFAULT_CHART_SERIES_COLORS, SUPPORTED_CHART_RENDER_TYPES} from "@msheet/charts";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import type {WorkbookChartTypeCommand} from "./workbook-chart-type";
import {getWorkbookChartSeriesReadModel} from "./workbook-chart-series-read-model";
import {getWorkbookChartSourceReadModel} from "./workbook-chart-source";
import {getWorkbookChartSourceCatalogReadModel} from "./workbook-chart-source-catalog";
import {getWorkbookChartCategoryReadModel} from "./workbook-chart-category";

function derive(snapshot: WorkbookSessionSnapshot, objectId: string) {
  const workbook = snapshot.workbook, object = workbook.object(objectId);
  if (object?.kind !== "chart") return null;
  const chart = object.chart ?? {}, protection = workbook.sheet(object.sheetId).protection;
  const enabled = !snapshot.editing && workbook.sheets.some(sheet => sheet.id === object.sheetId && sheet.visibility === "visible")
    && (!protection || protection.permissions.editObjects);
  const target = {objectId, sheetId: object.sheetId, expectedRevision: workbook.revision};
  const type = chart.type ?? "column";
  const series = getWorkbookChartSeriesReadModel(snapshot, objectId)!;
  const categories = getWorkbookChartCategoryReadModel(snapshot, objectId)!;
  const sources = getWorkbookChartSourceCatalogReadModel(snapshot, objectId)!;
  return ownData({...target, enabled, isPivotChart: chart.pivotChart ?? false,
    presentation: {type, title: chart.title ?? object.name, showTitle: chart.showTitle ?? true,
      showLegend: chart.showLegend ?? true, showCategoryAxis: chart.showCategoryAxis ?? true,
      showValueAxis: chart.showValueAxis ?? true, showGridlines: chart.showGridlines ?? true,
      dataLabels: chart.dataLabels ?? false, dataLabelOptions: chart.dataLabelOptions ?? {},
      dataOptions: chart.dataOptions ?? {}, axes: chart.axes ?? {}, style: chart.style ?? {}, legend: chart.legend ?? {}},
    chartTypes: SUPPORTED_CHART_RENDER_TYPES.map(chartType => ({type: chartType, selected: type === chartType,
      command: enabled ? {...target, kind: "session.setChartType", chartType} satisfies WorkbookChartTypeCommand : null})),
    customColors: workbook.customColors, seriesColorPalette: DEFAULT_CHART_SERIES_COLORS,
    source: getWorkbookChartSourceReadModel(snapshot, objectId)!, series, categories, sources,
    categoryCount: series.categoryCount, seriesCount: series.readError === null ? series.items.length : null,
    readErrors: [...new Set([series.readError, categories.readError, ...sources.errors.map(error => error.message)]
      .filter((message): message is string => message !== null))]});
}
const cache = new WeakMap<WorkbookSessionSnapshot, Map<string, ReturnType<typeof derive>>>();
/** Explicit ownership keeps an editor stable during cross-sheet reference picking. */
export function getWorkbookChartEditorReadModel(snapshot: WorkbookSessionSnapshot, objectId: string | null = snapshot.selectedSheetObjectId) {
  if (objectId === null) return null;
  let models = cache.get(snapshot);
  if (!models) {models = new Map(); cache.set(snapshot, models);}
  if (!models.has(objectId)) models.set(objectId, derive(snapshot, objectId));
  return models.get(objectId)!;
}
export type WorkbookChartEditorReadModel = NonNullable<ReturnType<typeof getWorkbookChartEditorReadModel>>;
