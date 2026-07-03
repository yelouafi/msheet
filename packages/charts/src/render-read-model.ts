import { normalizeChartSpec } from "@msheet/core/charts";
import type {
  ChartSheetObjectSpec,
  ChartType,
  ResolvedChartData,
} from "@msheet/core/types";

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
  | "missingValues";

export interface ChartValueAxisReadModel {
  baseline: number;
  max: number;
  min: number;
  positiveSpan: number;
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
  heightRatio: number;
  seriesIndex: number;
  seriesName: string;
  value: number | null;
}

export interface ChartColumnGroupReadModel {
  bars: readonly ChartColumnBarReadModel[];
  categoryIndex: number;
  name: string;
}

export interface ChartRenderReadModel {
  categories: readonly string[];
  chartType: ChartType;
  columnGroups: readonly ChartColumnGroupReadModel[];
  emptyReason?: ChartEmptyReason;
  kind: "chart-render";
  legendItems: readonly ChartLegendItemReadModel[];
  series: readonly ChartSeriesReadModel[];
  showLegend: boolean;
  status: ChartRenderStatus;
  title: string;
  valueAxis: ChartValueAxisReadModel;
}

export interface ChartRenderReadModelInput {
  chart?: ChartSheetObjectSpec;
  data: ResolvedChartData | null;
  fallbackTitle: string;
}

export function createChartRenderReadModel({
  chart,
  data,
  fallbackTitle,
}: ChartRenderReadModelInput): ChartRenderReadModel {
  const spec = normalizeChartSpec(chart);
  const title = spec.title?.trim() || fallbackTitle;
  const chartType = spec.type ?? "column";
  const showLegend = spec.showLegend ?? true;
  const categories = [...(data?.categories ?? [])];
  const series = (data?.series ?? []).map((item, index): ChartSeriesReadModel => ({
    color: DEFAULT_CHART_SERIES_COLORS[index % DEFAULT_CHART_SERIES_COLORS.length],
    index,
    name: item.name,
    values: item.values.map(normalizeChartValue),
  }));
  const valueAxis = createValueAxis(series);
  const columnGroups = categories.map((categoryName, categoryIndex): ChartColumnGroupReadModel => ({
    bars: series.map((item): ChartColumnBarReadModel => {
      const value = item.values[categoryIndex] ?? null;
      return {
        categoryIndex,
        categoryName,
        color: item.color,
        heightRatio: value === null
          ? 0
          : Math.max(0, value - valueAxis.baseline) / valueAxis.positiveSpan,
        seriesIndex: item.index,
        seriesName: item.name,
        value,
      };
    }),
    categoryIndex,
    name: categoryName,
  }));
  const emptyReason = getEmptyReason(data, categories, series);

  return {
    categories,
    chartType,
    columnGroups,
    emptyReason,
    kind: "chart-render",
    legendItems: !emptyReason && showLegend && series.length > 1
      ? series.map((item) => ({
          color: item.color,
          name: item.name,
          seriesIndex: item.index,
        }))
      : [],
    series,
    showLegend,
    status: emptyReason ? "empty" : "ready",
    title,
    valueAxis,
  };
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

function createValueAxis(series: readonly ChartSeriesReadModel[]): ChartValueAxisReadModel {
  const values = series.flatMap((item) => item.values)
    .filter((value): value is number => value !== null);
  const min = Math.min(0, ...values);
  const max = Math.max(1, ...values);
  return {
    baseline: 0,
    max,
    min,
    positiveSpan: Math.max(1, max),
  };
}

function normalizeChartValue(value: number | null): number | null {
  return typeof value === "number" && Number.isFinite(value) ? value : null;
}
