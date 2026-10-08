import type {
  ChartAxisGroup,
  ChartSeriesSpec,
  ChartType,
} from "@msheet/core/types";

const PRIMARY_AXIS_ONLY = ["primary"] as const satisfies readonly ChartAxisGroup[];
const PRIMARY_AND_SECONDARY_AXES = [
  "primary",
  "secondary",
] as const satisfies readonly ChartAxisGroup[];
const SECONDARY_AXIS_ONLY = ["secondary"] as const satisfies readonly ChartAxisGroup[];

const VERTICAL_COMBO_SERIES_TYPES = [
  "column",
  "line",
  "area",
  "scatter",
] as const satisfies readonly ChartType[];
const HORIZONTAL_COMBO_SERIES_TYPES = [
  "bar",
  "line",
] as const satisfies readonly ChartType[];
const SCATTER_SERIES_TYPES = ["scatter"] as const satisfies readonly ChartType[];
const BUBBLE_SERIES_TYPES = ["bubble"] as const satisfies readonly ChartType[];
const PIE_SERIES_TYPES = ["pie"] as const satisfies readonly ChartType[];
const DOUGHNUT_SERIES_TYPES = ["doughnut"] as const satisfies readonly ChartType[];

export interface ChartSeriesCapabilities {
  allowedAxisGroups: readonly ChartAxisGroup[];
  compatibleChartTypes: readonly ChartType[];
}

export function getChartSeriesCapabilities(
  chartType: ChartType,
  seriesChartType?: ChartType,
): ChartSeriesCapabilities {
  const compatibleChartTypes = getCompatibleChartSeriesTypes(chartType);
  const effectiveSeriesType = seriesChartType && compatibleChartTypes.includes(seriesChartType)
    ? seriesChartType
    : chartType;

  if (chartType === "pie" || chartType === "doughnut" || chartType === "bubble") {
    return {
      allowedAxisGroups: PRIMARY_AXIS_ONLY,
      compatibleChartTypes,
    };
  }

  return {
    allowedAxisGroups: chartType !== "scatter" && effectiveSeriesType === "scatter"
      ? SECONDARY_AXIS_ONLY
      : PRIMARY_AND_SECONDARY_AXES,
    compatibleChartTypes,
  };
}

export function normalizeChartSeriesCombination(
  chartType: ChartType,
  series: ChartSeriesSpec,
): ChartSeriesSpec {
  const capabilities = getChartSeriesCapabilities(chartType, series.chartType);
  const chartTypeOverride = series.chartType
    && capabilities.compatibleChartTypes.includes(series.chartType)
    ? series.chartType
    : undefined;
  const allowedAxisGroups = getChartSeriesCapabilities(
    chartType,
    chartTypeOverride,
  ).allowedAxisGroups;
  const requestedAxisGroup = series.axisGroup ?? "primary";
  const axisGroup = allowedAxisGroups.includes(requestedAxisGroup)
    ? requestedAxisGroup
    : allowedAxisGroups[0] ?? "primary";
  const normalized = { ...series };

  if (chartTypeOverride) {
    normalized.chartType = chartTypeOverride;
  } else {
    delete normalized.chartType;
  }
  if (axisGroup === "secondary") {
    normalized.axisGroup = "secondary";
  } else {
    delete normalized.axisGroup;
  }

  return normalized;
}

function getCompatibleChartSeriesTypes(chartType: ChartType): readonly ChartType[] {
  switch (chartType) {
    case "column":
    case "line":
    case "area":
      return VERTICAL_COMBO_SERIES_TYPES;
    case "bar":
      return HORIZONTAL_COMBO_SERIES_TYPES;
    case "scatter":
      return SCATTER_SERIES_TYPES;
    case "bubble":
      return BUBBLE_SERIES_TYPES;
    case "pie":
      return PIE_SERIES_TYPES;
    case "doughnut":
      return DOUGHNUT_SERIES_TYPES;
  }
}
