import { normalizeChartSpec } from "@msheet/core/charts";
import type {
  ChartSheetObjectSpec,
  ChartType,
  ResolvedChartData,
} from "@msheet/core/types";

export const SUPPORTED_CHART_RENDER_TYPES = ["column", "bar", "line"] as const satisfies readonly ChartType[];

export const DEFAULT_CHART_SERIES_COLORS = [
  "#4285f4",
  "#34a853",
  "#fbbc04",
  "#ea4335",
  "#7e57c2",
  "#00acc1",
] as const;

export type ChartRenderStatus = "ready" | "empty";

export type ChartEmptyReason =
  | "missingData"
  | "missingCategories"
  | "missingSeries"
  | "missingValues"
  | "unsupportedChartType";

export type ChartRenderKind =
  | "bar"
  | "column"
  | "line"
  | "unsupported";

export type ChartValueDirection =
  | "blank"
  | "negative"
  | "positive"
  | "zero";

export interface ChartValueAxisTickReadModel {
  isBaseline: boolean;
  label: string;
  ratio: number;
  value: number;
  xRatio: number;
  yRatio: number;
}

export interface ChartValueAxisReadModel {
  baseline: number;
  baselineRatio: number;
  baselineXRatio: number;
  baselineYRatio: number;
  max: number;
  min: number;
  positiveSpan: number;
  span: number;
  ticks: readonly ChartValueAxisTickReadModel[];
}

export interface ChartSeriesReadModel {
  color: string;
  index: number;
  name: string;
  values: readonly (number | null)[];
}

export interface ChartLegendItemReadModel {
  color: string;
  name: string;
  seriesIndex: number;
}

export interface ChartColumnBarReadModel {
  categoryIndex: number;
  categoryName: string;
  color: string;
  direction: ChartValueDirection;
  heightRatio: number;
  leftRatio: number;
  seriesIndex: number;
  seriesName: string;
  topRatio: number;
  value: number | null;
  valueLabel: string;
  valueRatio: number;
  widthRatio: number;
}

export interface ChartColumnGroupReadModel {
  bars: readonly ChartColumnBarReadModel[];
  categoryIndex: number;
  name: string;
}

export interface ChartLinePointReadModel {
  categoryIndex: number;
  categoryName: string;
  value: number | null;
  valueLabel: string;
  xRatio: number;
  yRatio: number;
}

export interface ChartLineSeriesReadModel {
  color: string;
  index: number;
  name: string;
  points: readonly ChartLinePointReadModel[];
  segments: readonly string[];
}

export interface ChartRenderReadModelBase {
  categories: readonly string[];
  chartType: ChartType;
  dataLabels: boolean;
  emptyReason?: ChartEmptyReason;
  legendItems: readonly ChartLegendItemReadModel[];
  series: readonly ChartSeriesReadModel[];
  showCategoryAxis: boolean;
  showGridlines: boolean;
  showLegend: boolean;
  showValueAxis: boolean;
  status: ChartRenderStatus;
  title: string;
  valueAxis: ChartValueAxisReadModel;
}

export interface ChartColumnRenderReadModel extends ChartRenderReadModelBase {
  columnGroups: readonly ChartColumnGroupReadModel[];
  kind: "column";
}

export interface ChartBarRenderReadModel extends ChartRenderReadModelBase {
  barGroups: readonly ChartColumnGroupReadModel[];
  kind: "bar";
}

export interface ChartLineRenderReadModel extends ChartRenderReadModelBase {
  kind: "line";
  lineSeries: readonly ChartLineSeriesReadModel[];
}

export interface ChartUnsupportedRenderReadModel extends ChartRenderReadModelBase {
  kind: "unsupported";
}

export type ChartRenderReadModel =
  | ChartBarRenderReadModel
  | ChartColumnRenderReadModel
  | ChartLineRenderReadModel
  | ChartUnsupportedRenderReadModel;

export interface ChartRenderReadModelInput {
  chart?: ChartSheetObjectSpec;
  data: ResolvedChartData | null;
  fallbackTitle: string;
  formatValue?: (value: number) => string;
}

export function createChartRenderReadModel({
  chart,
  data,
  fallbackTitle,
  formatValue,
}: ChartRenderReadModelInput): ChartRenderReadModel {
  const spec = normalizeChartSpec(chart);
  const title = spec.title?.trim() || fallbackTitle;
  const chartType = spec.type ?? "column";
  const showLegend = spec.showLegend ?? true;
  const formatLabel = formatValue ?? formatAxisTickLabel;
  const categories = [...(data?.categories ?? [])];
  const series = (data?.series ?? []).map((item, index): ChartSeriesReadModel => ({
    color: item.color
      ?? spec.series?.[index]?.color
      ?? spec.seriesStyles?.[index]?.color
      ?? DEFAULT_CHART_SERIES_COLORS[index % DEFAULT_CHART_SERIES_COLORS.length],
    index,
    name: item.name,
    values: item.values.map(normalizeChartValue),
  }));
  const valueAxis = createValueAxis(series, formatLabel);
  const barGroups = createBarGroups(categories, series, valueAxis, formatLabel);
  const lineSeries = createLineSeries(categories, series, valueAxis, formatLabel);
  const emptyReason = getEmptyReason(data, categories, series);
  const unsupportedReason = isSupportedChartRenderType(chartType)
    ? emptyReason
    : "unsupportedChartType";
  const baseModel = {
    categories,
    chartType,
    dataLabels: spec.dataLabels ?? false,
    emptyReason: unsupportedReason,
    legendItems: !unsupportedReason && showLegend && series.length > 1
      ? series.map((item) => ({
          color: item.color,
          name: item.name,
          seriesIndex: item.index,
        }))
      : [],
    series,
    showCategoryAxis: spec.showCategoryAxis ?? true,
    showGridlines: spec.showGridlines ?? true,
    showLegend,
    showValueAxis: spec.showValueAxis ?? true,
    status: unsupportedReason ? "empty" as const : "ready" as const,
    title,
    valueAxis,
  };

  switch (chartType) {
    case "bar":
      return {
        ...baseModel,
        barGroups,
        kind: "bar",
      };
    case "line":
      return {
        ...baseModel,
        kind: "line",
        lineSeries,
      };
    case "column":
      return {
        ...baseModel,
        columnGroups: barGroups,
        kind: "column",
      };
    case "area":
    case "doughnut":
    case "pie":
    case "scatter":
      return {
        ...baseModel,
        kind: "unsupported",
      };
  }
}

export function isSupportedChartRenderType(type: ChartType): boolean {
  return SUPPORTED_CHART_RENDER_TYPES.includes(type as (typeof SUPPORTED_CHART_RENDER_TYPES)[number]);
}

function getEmptyReason(
  data: ResolvedChartData | null,
  categories: readonly string[],
  series: readonly ChartSeriesReadModel[],
): ChartEmptyReason | undefined {
  if (!data) return "missingData";
  if (categories.length === 0) return "missingCategories";
  if (series.length === 0) return "missingSeries";
  if (!series.some((item) => item.values.some((value) => value !== null))) return "missingValues";
  return undefined;
}

function createValueAxis(
  series: readonly ChartSeriesReadModel[],
  formatLabel: (value: number) => string,
): ChartValueAxisReadModel {
  const values = series.flatMap((item) => item.values)
    .filter((value): value is number => value !== null);
  const domain = createValueAxisDomain(values);
  const step = getNiceTickStep(domain.max - domain.min || 1);
  const min = normalizeTickValue(Math.floor(domain.min / step) * step);
  const max = normalizeTickValue(Math.ceil(domain.max / step) * step);
  const span = max - min || 1;
  const baseline = clampValue(0, min, max);
  const baselineRatio = normalizeAxisValue(baseline, min, span);
  return {
    baseline,
    baselineRatio,
    baselineXRatio: baselineRatio,
    baselineYRatio: 1 - baselineRatio,
    max,
    min,
    positiveSpan: Math.max(1, max),
    span,
    ticks: createValueAxisTicks(min, max, step, span, formatLabel),
  };
}

/**
 * Rounds a quarter of the domain span to a 1/2/5 × 10ⁿ step so tick values
 * land on round numbers.
 */
function getNiceTickStep(span: number): number {
  const roughStep = span / 4;
  const magnitude = Math.pow(10, Math.floor(Math.log10(roughStep)));
  const fraction = roughStep / magnitude;
  const niceFraction = fraction < 1.5 ? 1 : fraction < 3 ? 2 : fraction < 7 ? 5 : 10;
  return niceFraction * magnitude;
}

function createBarGroups(
  categories: readonly string[],
  series: readonly ChartSeriesReadModel[],
  valueAxis: ChartValueAxisReadModel,
  formatLabel: (value: number) => string,
): ChartColumnGroupReadModel[] {
  return categories.map((categoryName, categoryIndex): ChartColumnGroupReadModel => ({
    bars: series.map((item): ChartColumnBarReadModel => {
      const value = item.values[categoryIndex] ?? null;
      const valueRatio = value === null
        ? valueAxis.baselineRatio
        : normalizeAxisValue(value, valueAxis.min, valueAxis.span);
      const valueYRatio = 1 - valueRatio;
      const heightRatio = value === null
        ? 0
        : Math.abs(valueYRatio - valueAxis.baselineYRatio);
      const widthRatio = value === null
        ? 0
        : Math.abs(valueRatio - valueAxis.baselineXRatio);
      return {
        categoryIndex,
        categoryName,
        color: item.color,
        direction: getValueDirection(value, valueAxis.baseline),
        heightRatio,
        leftRatio: Math.min(valueRatio, valueAxis.baselineXRatio),
        seriesIndex: item.index,
        seriesName: item.name,
        topRatio: Math.min(valueYRatio, valueAxis.baselineYRatio),
        value,
        valueLabel: value === null ? "" : formatLabel(value),
        valueRatio,
        widthRatio,
      };
    }),
    categoryIndex,
    name: categoryName,
  }));
}

function createLineSeries(
  categories: readonly string[],
  series: readonly ChartSeriesReadModel[],
  valueAxis: ChartValueAxisReadModel,
  formatLabel: (value: number) => string,
): ChartLineSeriesReadModel[] {
  const denominator = Math.max(1, categories.length - 1);
  return series.map((item): ChartLineSeriesReadModel => {
    const points = categories.map((categoryName, categoryIndex): ChartLinePointReadModel => {
      const value = item.values[categoryIndex] ?? null;
      return {
        categoryIndex,
        categoryName,
        value,
        valueLabel: value === null ? "" : formatLabel(value),
        xRatio: categories.length === 1 ? 0.5 : categoryIndex / denominator,
        yRatio: value === null
          ? valueAxis.baselineYRatio
          : 1 - normalizeAxisValue(value, valueAxis.min, valueAxis.span),
      };
    });
    return {
      color: item.color,
      index: item.index,
      name: item.name,
      points,
      segments: createLinePathSegments(points),
    };
  });
}

function createLinePathSegments(points: readonly ChartLinePointReadModel[]): string[] {
  const segments: string[] = [];
  let active: string[] = [];
  for (const point of points) {
    if (point.value === null) {
      if (active.length > 0) {
        segments.push(active.join(" "));
        active = [];
      }
      continue;
    }

    const command = active.length === 0 ? "M" : "L";
    active.push(`${command} ${formatRatio(point.xRatio)} ${formatRatio(point.yRatio)}`);
  }
  if (active.length > 0) {
    segments.push(active.join(" "));
  }
  return segments;
}

function formatRatio(value: number): string {
  return Number.isFinite(value) ? Number(value.toFixed(4)).toString() : "0";
}

function createValueAxisDomain(values: readonly number[]): { max: number; min: number } {
  if (values.length === 0) {
    return { max: 1, min: 0 };
  }

  const rawMin = Math.min(...values);
  const rawMax = Math.max(...values);
  if (rawMin === 0 && rawMax === 0) {
    return { max: 1, min: -1 };
  }

  return {
    max: Math.max(0, rawMax),
    min: Math.min(0, rawMin),
  };
}

function createValueAxisTicks(
  min: number,
  max: number,
  step: number,
  span: number,
  formatLabel: (value: number) => string,
): ChartValueAxisTickReadModel[] {
  const count = Math.max(1, Math.round((max - min) / step));
  return Array.from({ length: count + 1 }, (_, index) => (
    normalizeTickValue(min + index * step)
  )).map((value): ChartValueAxisTickReadModel => {
    const ratio = normalizeAxisValue(value, min, span);
    return {
      isBaseline: value === 0,
      label: formatLabel(value),
      ratio,
      value,
      xRatio: ratio,
      yRatio: 1 - ratio,
    };
  });
}

function normalizeAxisValue(value: number, min: number, span: number): number {
  return clampRatio((value - min) / span);
}

function clampRatio(value: number): number {
  if (!Number.isFinite(value)) return 0;
  return Math.min(1, Math.max(0, value));
}

function clampValue(value: number, min: number, max: number): number {
  return Math.min(max, Math.max(min, value));
}

function getValueDirection(value: number | null, baseline: number): ChartValueDirection {
  if (value === null) return "blank";
  if (value > baseline) return "positive";
  if (value < baseline) return "negative";
  return "zero";
}

function normalizeTickValue(value: number): number {
  const rounded = Number(value.toFixed(8));
  return Object.is(rounded, -0) ? 0 : rounded;
}

function formatAxisTickLabel(value: number): string {
  if (Object.is(value, -0)) return "0";
  return Number.isInteger(value)
    ? String(value)
    : Number(value.toFixed(2)).toString();
}

function normalizeChartValue(value: number | null): number | null {
  return typeof value === "number" && Number.isFinite(value) ? value : null;
}
