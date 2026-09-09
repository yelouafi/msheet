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
