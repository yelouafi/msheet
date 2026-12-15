import type { ChartAxisGroup, ChartCategoryStyle, ChartType, ChartSheetObjectSpec, ChartSeriesSpec, ResolvedChartSeries } from "@msheet/core/types";
import { positionChartCategoryStyles } from "@msheet/core/charts";
import { createChartRenderViewModel, type ChartRenderViewModelInput } from "./render-read-model";

/** Structural read port: workbook samples may carry additional value/provenance
 * metadata. The renderer only consumes numeric samples and logical identity. */
export interface ChartPointRenderData {
  readonly chartType: ChartType;
  /** `presentationIndex` names the `categoryStyles` entry the workbook resolved for the category. */
  readonly categories: readonly {readonly index: number; readonly text: string; readonly presentationIndex?: number}[];
  readonly series: readonly {
    readonly name: string;
    readonly chartType: ChartType;
    readonly sourceIndex?: number;
    readonly presentationIndex?: number;
    readonly semanticKey?: string;
    readonly axisGroup?: ChartAxisGroup;
    readonly color?: string;
    readonly points: readonly {readonly index: number; readonly y: {readonly numericValue: number | null};
      readonly x?: {readonly numericValue: number | null}; readonly bubbleSize?: {readonly numericValue: number | null}}[];
  }[];
}
type ReadonlyData<T> = T extends object ? {readonly [K in keyof T]: ReadonlyData<T[K]>} : T;
type MutableData<T> = T extends object ? {-readonly [K in keyof T]: MutableData<T[K]>} : T;

/** Presentation only: reference resolution is exclusively the workbook's job. */
export type ChartPointPresentation = ReadonlyData<
  Omit<ChartSheetObjectSpec, "source" | "categorySource" | "categoryStyles" | "series" | "pivotChart"> & {
    categoryStyles?: Omit<ChartCategoryStyle, "sourceLine">[];
    series?: Omit<ChartSeriesSpec, "sourceLine" | "valuesSource" | "xValuesSource" | "bubbleSizeSource" | "nameSource">[];
  }
>;
export interface ChartPointRenderViewModelInput extends Omit<ChartRenderViewModelInput, "data" | "chart"> {
  data: ChartPointRenderData | null;
  chart?: ChartPointPresentation;
}

function copyPresentationData<T>(value: T): MutableData<T> {
  if (Array.isArray(value)) return value.map(copyPresentationData) as MutableData<T>;
  if (value && typeof value === "object") {
    return Object.fromEntries(Object.entries(value).map(([key, item]) => [key, copyPresentationData(item)])) as MutableData<T>;
  }
  return value as MutableData<T>;
}

function presentationSpec(chart: ChartPointPresentation | undefined, data: ChartPointRenderData | null): ChartSheetObjectSpec | undefined {
  if (!chart) return undefined;
  // Category styles are keyed by the workbook's resolution, never by authored position.
  const categoryStyles = positionChartCategoryStyles(chart.categoryStyles, (data?.categories ?? []).flatMap(category =>
    category.presentationIndex === undefined ? [] : [[category.index, category.presentationIndex] as const]));
  // Select fields explicitly: structural callers may carry workbook references
  // beyond this port. Never traverse or normalize those extra properties.
  return copyPresentationData({
    axes: chart.axes, categoryStyles,
    dataLabelOptions: chart.dataLabelOptions, dataLabels: chart.dataLabels,
    dataOptions: chart.dataOptions, legend: chart.legend,
    series: chart.series?.map((series, index) => ({axisGroup: series.axisGroup,
      chartType: series.chartType, color: series.color, name: series.name,
      // The legacy renderer normalizes series with an ordinal. This local slot only
      // transports presentation; workbook data already supplies the resolved identity.
      semanticKey: series.semanticKey, sourceIndex: series.sourceIndex ?? index, style: series.style})),
    seriesStyles: chart.seriesStyles, showCategoryAxis: chart.showCategoryAxis,
    showGridlines: chart.showGridlines, showLegend: chart.showLegend,
    showTitle: chart.showTitle, showValueAxis: chart.showValueAxis,
    style: chart.style, title: chart.title, titleOptions: chart.titleOptions, type: chart.type,
  });
}

/** Join categorical samples to the shared axis by original index. Scatter and
 * bubble samples retain their own positions, so independently filtered series
 * cannot be shifted by another series' category list. Never mutate the read port. */
export function createChartPointRenderViewModel({data, chart, ...options}: ChartPointRenderViewModelInput) {
  const presentation = presentationSpec(chart, data);
  if (!data) return createChartRenderViewModel({...options, chart: presentation, data: null});
  const categoryIndexes = data.categories.map(category => category.index);
  if (new Set(categoryIndexes).size !== categoryIndexes.length || categoryIndexes.some(index => !Number.isSafeInteger(index) || index < 0))
    throw new TypeError("Chart categories require unique logical indices.");
  // A short explicit category source does not truncate independently authored
  // values. Preserve unmatched categorical samples with positional labels.
  const categories = data.categories.map(category => category.text);
  const knownIndexes = new Set(categoryIndexes);
  const extraIndexes = new Set<number>();
  for (const item of data.series) {
    if (item.chartType === "scatter" || item.chartType === "bubble") continue;
    for (const point of item.points) {
      if (!knownIndexes.has(point.index)) extraIndexes.add(point.index);
    }
  }
  for (const index of [...extraIndexes].sort((a, b) => a - b)) {
    categoryIndexes.push(index);
    categories.push(String(index + 1));
  }
  const series: ResolvedChartSeries[] = data.series.map(item => {
    const points = new Map<number, typeof item.points[number]>();
    let previous = -1;
    for (const point of item.points) {
      if (!Number.isSafeInteger(point.index) || point.index <= previous) throw new TypeError("Chart points require ordered unique logical indices.");
      previous = point.index; points.set(point.index, point);
    }
    const paired = item.chartType === "scatter" || item.chartType === "bubble";
    const positions = paired ? item.points.map(point => point.index) : categoryIndexes;
    const hasX = item.points.some(point => point.x !== undefined), hasSize = item.points.some(point => point.bubbleSize !== undefined);
    return {name: item.name, chartType: item.chartType,
      ...(item.sourceIndex === undefined ? {} : {sourceIndex: item.sourceIndex}),
      ...(item.presentationIndex === undefined ? {} : {presentationIndex: item.presentationIndex}),
      ...(item.semanticKey === undefined ? {} : {semanticKey: item.semanticKey}),
      ...(item.axisGroup ? {axisGroup: item.axisGroup} : {}), ...(item.color ? {color: item.color} : {}),
      values: positions.map(index => points.get(index)?.y.numericValue ?? null),
      ...(paired ? {pointIndexes: positions} : {}),
      ...(hasX ? {xValues: positions.map(index => points.get(index)?.x?.numericValue ?? null)} : {}),
      ...(hasSize ? {bubbleSizes: positions.map(index => points.get(index)?.bubbleSize?.numericValue ?? null)} : {})};
  });
  return createChartRenderViewModel({...options, chart: {...presentation, type: presentation?.type ?? data.chartType},
    data: {categories, categoryIndexes, series}});
}
