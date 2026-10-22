import {ownData, type Immutable} from "@msheet/core/owned-data";
import type {ChartType} from "@msheet/core/types";
import {
  isSupportedChartRenderType,
  normalizeChartSeriesCombination,
  getChartPresentationColor,
  mergeChartSeriesStyles,
} from "@msheet/charts";
import type {ChartSeriesSpec} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {materializeWorkbookChartSeriesStyles, materializeWorkbookChartSeriesIdentity} from "./workbook-chart-series-style";
export interface WorkbookChartTypeCommand {
  readonly kind: "session.setChartType";
  readonly objectId: string;
  readonly sheetId: string;
  readonly expectedRevision: number;
  readonly chartType: ChartType;
}
export function prepareWorkbookChartType(workbook: WorkbookSessionSnapshot["workbook"], command: WorkbookChartTypeCommand) {
  const rejected = (message: string) => ({status: "rejected" as const, code: "invalidChartType", message});
  const object = workbook.object(command.objectId);
  if (object?.kind !== "chart" || object.sheetId !== command.sheetId
    || !workbook.sheets.some(sheet => sheet.id === object.sheetId && sheet.visibility === "visible"))
    return rejected("The chart is no longer available on this worksheet.");
  if (!isSupportedChartRenderType(command.chartType)) return rejected("Unknown chart type.");
  const chart = object.chart ?? {}, type = command.chartType;
  const definitions = workbook.chartSeriesDefinitions(object.id);
  const source = chart.source?.kind === "range" && (type === "bubble" || chart.type === "bubble")
    ? {...chart.source, layout: "bubble" as const} : chart.source;
  let series: readonly Immutable<ChartSeriesSpec>[] | undefined = chart.series;
  if (type === "pie") {
    const visible = workbook.chartData(object.id)?.series[0];
    let retained: Immutable<ChartSeriesSpec>[];
    if (chart.pivotChart) {
      retained = [...(chart.series ?? [])];
      for (const [visibleIndex, resolved] of (workbook.chartData(object.id, "unfiltered")?.series ?? []).entries()) {
        if (!resolved.semanticKey) continue;
        let index = retained.findIndex(spec => spec.semanticKey === resolved.semanticKey);
        if (index < 0) index = retained.findIndex(spec => spec.semanticKey === undefined && spec.sourceIndex === resolved.sourceIndex
          && !spec.valuesSource && !spec.xValuesSource && !spec.bubbleSizeSource && !spec.nameSource);
        const previous = index >= 0 ? retained[index] : {};
        const style = mergeChartSeriesStyles(chart.seriesStyles?.[resolved.presentationIndex ?? resolved.sourceIndex ?? visibleIndex], previous.style);
        const spec = {...previous, semanticKey: resolved.semanticKey,
          color: getChartPresentationColor(resolved.presentationIndex ?? visibleIndex, resolved.color, style, chart.style?.palette), ...(style ? {style} : {})};
        if (index >= 0) retained[index] = spec; else retained.push(spec);
      }
    } else retained = materializeWorkbookChartSeriesStyles(chart, definitions?.series ?? []);
    let preferred = visible?.semanticKey ? retained.findIndex(spec => spec.semanticKey === visible.semanticKey)
      : visible?.presentationIndex ?? definitions?.implicitBubblePresentationIndex ?? 0;
    if (preferred < 0 || preferred >= retained.length) preferred = 0;
    series = retained.length ? [retained[preferred], ...retained.filter((_, index) => index !== preferred)] : chart.series;
  }
  if (series) series = materializeWorkbookChartSeriesIdentity({...chart, type, ...(source ? {source} : {})}, series, definitions?.sourceSeries);
  if (type === "bubble" && chart.type === "pie" && source?.kind === "range" && series?.length === 3
    && series.every(spec => spec.sourceIndex !== undefined && spec.sourceIndex >= 0 && spec.sourceIndex < 3
      && !spec.valuesSource && !spec.xValuesSource && !spec.bubbleSizeSource)
    && new Set(series.map(spec => spec.sourceIndex)).size === 3) series = [...series].sort((a, b) => a.sourceIndex! - b.sourceIndex!);
  series = series?.map(spec => {
    const {chartType, axisGroup, ...rest} = spec;
    return {...rest, ...normalizeChartSeriesCombination(type, {chartType, axisGroup})};
  });
  const {source: _source, series: _series, seriesStyles, ...rest} = chart;
  return ownData({status: "prepared" as const, command: {kind: "chart.update" as const, objectId: object.id,
    definition: {sheetId: object.sheetId, name: object.name, zIndex: object.zIndex, anchor: object.anchor,
      chart: {...rest, type, ...(source ? {source} : {}), ...(series ? {series} : {}), ...(type !== "pie" && seriesStyles ? {seriesStyles} : {})}}}});
}
