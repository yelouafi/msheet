import {chartUsesSourceIndex, chartSourceLineIdentity, chartCategoryLineOrientation, chartCategoryLineKey} from "../chart-series-source";
import type { ChartSheetObjectSpec } from "../model/chart";
import type { Immutable } from "../internal/owned-data";
import type { ChartType } from "@msheet/core/types";
import { readDocumentRecord } from "../model/document-record";
import type { CalculationBudget } from "../model/calculation-limits";
import { decodeDocumentChartRecord, decodeDocumentChartSeriesStyle, decodeDocumentChartStyle } from "./document-chart-style";
import { decodeDocumentChartSource, decodeDocumentChartRange } from "./document-chart-source";
import { decodeDocumentChartSeries, documentChartTypes } from "./document-chart-series";
import { decodeDocumentChartAnnotations } from "./document-chart-annotations";

const fields = {axes: true, categorySource: true, categoryStyles: true, dataLabelOptions: true, dataLabels: true, dataOptions: true,
  legend: true, pivotChart: true, series: true, seriesStyles: true, showCategoryAxis: true, showGridlines: true, showLegend: true,
  showTitle: true, showValueAxis: true, source: true, style: true, title: true, titleOptions: true, type: true} satisfies Record<keyof ChartSheetObjectSpec, true>;

/** Complete saved chart payload. Preserve authored options rather than running
 * the authoring normalizer, which can trim text, drop flags and add defaults. */
export function decodeDocumentChart(input: unknown,
  context: Omit<Parameters<typeof decodeDocumentChartSource>[1], "pivotChart">, budget: CalculationBudget,
  /** A chart edit may retire category styles before identity validation (source changes). */
  retainCategoryStyles?: (chart: Immutable<ChartSheetObjectSpec>) => Immutable<ChartSheetObjectSpec>) {
  const captured = readDocumentRecord(input, Object.keys(fields));
  const boolean = (input: unknown) => {if (typeof input !== "boolean") throw new TypeError("Invalid chart flag."); return input;};
  const pivotChart = captured.pivotChart === undefined ? false : boolean(captured.pivotChart);
  // Detached PivotCharts retain their presentation identities, including sourceIndex.
  function styles(input: unknown, budget: CalculationBudget, lines = false) {
    if (!Array.isArray(input)) throw new TypeError("Invalid chart style list.");
    budget.charge("maxMaterializedCells", input.length);
    const result = [];
    for (let index = 0; index < input.length; index++) {
      const item = Object.getOwnPropertyDescriptor(input, String(index));
      if (!item || !("value" in item)) throw new TypeError("Invalid chart style entry.");
      const record = lines && item.value !== null && typeof item.value === "object" ? {...item.value as Record<string, unknown>} : undefined;
      const sourceLine = record?.sourceLine;
      if (record) delete record.sourceLine;
      const style = decodeDocumentChartSeriesStyle(record ?? item.value, budget);
      if (sourceLine === undefined) {result.push(style); continue;}
      readDocumentRecord(sourceLine, ["sheetId", "range"]);
      result.push({...style, sourceLine: decodeDocumentChartRange(sourceLine, context.sheets, budget)});
    }
    return result;
  }
  const decoded = decodeDocumentChartRecord<ChartSheetObjectSpec>(captured, {
    axes: (value, budget) => decodeDocumentChartAnnotations({axes: value}, context.sheets, budget).axes!,
    legend: (value, budget) => decodeDocumentChartAnnotations({legend: value}, context.sheets, budget).legend!,
    titleOptions: (value, budget) => decodeDocumentChartAnnotations({titleOptions: value}, context.sheets, budget).titleOptions!,
    dataOptions: (value, budget) => decodeDocumentChartAnnotations({dataOptions: value}, context.sheets, budget).dataOptions!,
    dataLabelOptions: (value, budget) => decodeDocumentChartAnnotations({dataLabelOptions: value}, context.sheets, budget).dataLabelOptions!,
    categorySource: (value, budget) => decodeDocumentChartRange(value, context.sheets, budget),
    categoryStyles: (value, budget) => styles(value, budget, true), seriesStyles: styles, style: decodeDocumentChartStyle,
    series: (value, budget) => decodeDocumentChartSeries(value, context.sheets, budget),
    source: (value, budget) => decodeDocumentChartSource(value, {...context, pivotChart}, budget),
    dataLabels: boolean, pivotChart: boolean, showCategoryAxis: boolean, showGridlines: boolean, showLegend: boolean, showTitle: boolean, showValueAxis: boolean,
    title: value => {if (typeof value !== "string") throw new TypeError("Invalid chart title."); return value;},
    type: value => {if (typeof value !== "string" || !documentChartTypes.includes(value as ChartType)) throw new TypeError("Invalid chart type."); return value as ChartType;},
  }, budget);
  const chart = retainCategoryStyles ? retainCategoryStyles(decoded) : decoded;
  const ordinal = chartUsesSourceIndex(chart), seen = new Set<string>();
  for (const series of chart.series ?? []) {
    if (ordinal ? series.sourceLine !== undefined : series.sourceIndex !== undefined)
      throw new TypeError("Invalid chart series source identity class.");
    if (series.sourceLine && chart.source) {
      const identity = chartSourceLineIdentity(series.sourceLine, chart.source.orientation);
      if (!identity) throw new TypeError("A chart source line must occupy one series-axis coordinate.");
      const key = JSON.stringify([identity.sheetId, identity.axis, identity.coordinate]);
      if (seen.has(key)) throw new TypeError("Duplicate chart source line.");
      seen.add(key);
    }
  }
  const categoryOrientation = chartCategoryLineOrientation(chart), lines = new Set<string>();
  for (const style of chart.categoryStyles ?? []) {
    if ((categoryOrientation === undefined) !== (style.sourceLine === undefined))
      throw new TypeError("Invalid chart category style identity class.");
    if (!style.sourceLine || !categoryOrientation) continue;
    const key = chartCategoryLineKey(style.sourceLine, categoryOrientation);
    if (!key) throw new TypeError("A chart category line must occupy one category-axis coordinate.");
    if (lines.has(key)) throw new TypeError("Duplicate chart category line.");
    lines.add(key);
  }
  return chart;
}
