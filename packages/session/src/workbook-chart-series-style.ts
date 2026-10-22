import {chartUsesSourceIndex, resolveChartSeriesSource, type WorkbookChartSeriesDefinitions} from "@msheet/workbook-runtime";
import {getChartPresentationColor, mergeChartSeriesStyles} from "@msheet/charts";
import type {Immutable} from "@msheet/core/owned-data";
import type {ChartSeriesSpec, ChartSheetObjectSpec} from "@msheet/workbook-runtime";
/** Keep effective colors and nested styles attached to retained series during reordering. */
export function materializeWorkbookChartSeriesStyles(chart: Immutable<ChartSheetObjectSpec>, definitions: readonly Immutable<ChartSeriesSpec>[]) {
  return definitions.map((spec, index) => {
    const style = mergeChartSeriesStyles(chart.seriesStyles?.[index], spec.style);
    const authoredColor = spec.color ?? spec.style?.color ?? spec.style?.fill?.color ?? spec.style?.line?.color;
    return {...spec, ...(style ? {style} : {}), color: getChartPresentationColor(index, authoredColor, style, chart.style?.palette)};
  });
}

/** Persist the identity required by the chart class, from raw source vectors. */
export function materializeWorkbookChartSeriesIdentity(chart: Immutable<ChartSheetObjectSpec>, series: readonly Immutable<ChartSeriesSpec>[],
  sources: WorkbookChartSeriesDefinitions["sourceSeries"]) {
  const ordinal = chartUsesSourceIndex(chart);
  return series.flatMap(spec => {
    if (ordinal ? !spec.sourceLine : spec.sourceIndex === undefined) return [spec];
    const source = resolveChartSeriesSource(spec, sources, chart.source?.orientation);
    const reference = source?.sourceLines?.[0] ?? source?.valuesSource;
    if (!source || !ordinal && !reference) return [];
    const {sourceIndex: _index, sourceLine: _line, ...rest} = spec;
    return [{...rest, ...(ordinal ? {sourceIndex: source.sourceIndex} : {sourceLine: reference})}];
  });
}
