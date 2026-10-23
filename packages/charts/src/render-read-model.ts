import { normalizeChartSpec } from "@msheet/core/charts";
import { formatNumericForDisplay } from "@msheet/core/numeric";
import type {
  ChartAxisGroup,
  ChartAxisSpec,
  ChartBlankCellMode,
  ChartDataLabelsSpec,
  ChartLegendSpec,
  ChartLineDashStyle,
  ChartMarkerShape,
  ChartSeriesSpec,
  ChartSeriesStyle,
  ChartSheetObjectSpec,
  ChartType,
  ResolvedChartData,
  ResolvedChartSeries,
} from "@msheet/core/types";
import {
  normalizeChartSeriesCombination,
} from "./chart-capabilities";

export const SUPPORTED_CHART_RENDER_TYPES = [
  "column",
  "bar",
  "line",
  "area",
  "pie",
  "doughnut",
  "scatter",
  "bubble",
] as const satisfies readonly ChartType[];

const DOUGHNUT_INNER_RADIUS_RATIO = 0.58;
const CIRCULAR_DATA_LABEL_VIEWBOX_RADIUS = 1.28;

export const DEFAULT_CHART_SERIES_COLORS = [
  "#4285f4",
  "#34a853",
  "#fbbc04",
  "#ea4335",
  "#7e57c2",
  "#00acc1",
] as const;

/** Default marker outline color when a series style names none. */
export const DEFAULT_CHART_MARKER_LINE_COLOR = "#ffffff";

/** Fixed stroke colors of chart chrome drawn inside the plot (axes, gridlines, slice borders, leader lines). */
export const CHART_RENDER_COLORS = Object.freeze({
  axisBaseline: "#9ca3af",
  gridline: "#e5e7eb",
  sliceBorder: "#ffffff",
  leaderLine: "#6b7280",
});

/** Series color palettes offered by the chart editor; `default` uses DEFAULT_CHART_SERIES_COLORS. */
export const CHART_COLOR_PALETTE_PRESETS = Object.freeze([
  {id: "default", colors: undefined},
  {id: "office", colors: Object.freeze(["#4472c4", "#ed7d31", "#a5a5a5", "#ffc000", "#5b9bd5", "#70ad47"])},
  {id: "earth", colors: Object.freeze(["#264653", "#2a9d8f", "#e9c46a", "#f4a261", "#e76f51"])},
  {id: "spectrum", colors: Object.freeze(["#5e35b1", "#3949ab", "#1e88e5", "#00acc1", "#43a047", "#fdd835"])},
] as const);

export type ChartRenderStatus = "ready" | "empty";

export type ChartEmptyReason =
  | "missingData"
  | "missingBubbleMapping"
  | "missingCategories"
  | "missingSeries"
  | "missingValues"
  | "unsupportedChartType";

export type ChartRenderKind =
  | "area"
  | "bar"
  | "column"
  | "combo"
  | "doughnut"
  | "line"
  | "pie"
  | "scatter"
  | "bubble"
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
  crossingRatio: number;
  crossingValue: number;
  crossingXRatio: number;
  crossingYRatio: number;
  invalidValueCount: number;
  logBase: number;
  max: number;
  min: number;
  numberFormat?: string;
  positiveSpan: number;
  scale: "linear" | "logarithmic";
  span: number;
  ticks: readonly ChartValueAxisTickReadModel[];
}

export interface ChartCategoryAxisLabelReadModel {
  categoryIndex: number;
  label: string;
  xRatio: number;
  yRatio: number;
}

export interface ChartCategoryAxisReadModel {
  labelRotation: number;
  labels: readonly ChartCategoryAxisLabelReadModel[];
  position: "bottom" | "left" | "right" | "top";
  reverse: boolean;
}

export interface ChartSeriesReadModel {
  axisGroup?: ChartAxisGroup;
  bubbleSizes?: readonly (number | null)[];
  chartType?: ChartType;
  color: string;
  index: number;
  name: string;
  pointIndexes?: readonly number[];
  style: ChartSeriesStyleReadModel;
  values: readonly (number | null)[];
  xValues?: readonly (number | null)[];
}

export interface ChartFillStyleReadModel {
  color: string;
  opacity: number;
}

export interface ChartLineStyleReadModel {
  color: string;
  dash: ChartLineDashStyle;
  dashArray?: string;
  opacity: number;
  visible: boolean;
  width: number;
}

export interface ChartMarkerStyleReadModel {
  fill: ChartFillStyleReadModel;
  line: ChartLineStyleReadModel;
  shape: Exclude<ChartMarkerShape, "automatic">;
  size: number;
  visible: boolean;
}

export interface ChartSeriesStyleReadModel {
  fill: ChartFillStyleReadModel;
  line: ChartLineStyleReadModel;
  marker: ChartMarkerStyleReadModel;
}

export interface ChartLegendItemReadModel {
  categoryIndex?: number;
  color: string;
  name: string;
  seriesIndex: number;
}

export interface ChartLegendReadModel {
  overlay: boolean;
  position: NonNullable<ChartLegendSpec["position"]>;
}

export interface ChartDataLabelOptionsReadModel {
  numberFormat?: string;
  position: NonNullable<ChartDataLabelsSpec["position"]>;
  separator: string;
  showCategoryName: boolean;
  showLegendKey: boolean;
  showPercentage: boolean;
  showSeriesName: boolean;
  showValue: boolean;
}

export interface ChartColumnBarReadModel {
  axisGroup: ChartAxisGroup;
  categoryIndex: number;
  categoryName: string;
  color: string;
  columnLeftRatio: number;
  columnWidthRatio: number;
  dataLabelText: string;
  direction: ChartValueDirection;
  heightRatio: number;
  leftRatio: number;
  seriesIndex: number;
  seriesName: string;
  style: ChartSeriesStyleReadModel;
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
  dataLabelText: string;
  value: number | null;
  valueLabel: string;
  xRatio: number;
  yRatio: number;
}

export interface ChartLineSeriesReadModel {
  axisGroup: ChartAxisGroup;
  baselineXRatio: number;
  baselineYRatio: number;
  color: string;
  index: number;
  name: string;
  points: readonly ChartLinePointReadModel[];
  segments: readonly string[];
  style: ChartSeriesStyleReadModel;
}

export interface ChartAreaSeriesReadModel extends ChartLineSeriesReadModel {
  areas: readonly string[];
}

export interface ChartPieSliceReadModel {
  categoryIndex: number;
  categoryName: string;
  color: string;
  dataLabelText: string;
  endRatio: number;
  innerRadiusRatio: number;
  labelX: number;
  labelXRatio: number;
  labelY: number;
  labelYRatio: number;
  labelAlign: "center" | "left" | "right";
  leaderLine?: string;
  path: string;
  percentage: number;
  percentageLabel: string;
  outerRadiusRatio: number;
  seriesIndex: number;
  seriesName: string;
  startRatio: number;
  value: number;
  valueLabel: string;
}

export interface ChartScatterPointReadModel extends ChartLinePointReadModel {
  xLabel: string;
  xValue: number | null;
}

export interface ChartScatterSeriesReadModel {
  axisGroup: ChartAxisGroup;
  color: string;
  index: number;
  name: string;
  points: readonly ChartScatterPointReadModel[];
  segments: readonly string[];
  style: ChartSeriesStyleReadModel;
}

export interface ChartBubblePointReadModel extends ChartScatterPointReadModel {
  bubbleSize: number;
  bubbleSizeLabel: string;
  radiusRatio: number;
}

export interface ChartBubbleSeriesReadModel {
  axisGroup: "primary";
  color: string;
  index: number;
  name: string;
  points: readonly ChartBubblePointReadModel[];
  style: ChartSeriesStyleReadModel;
}

export interface ChartRenderReadModelBase {
  blankCellMode: ChartBlankCellMode;
  categories: readonly string[];
  categoryAxis: ChartCategoryAxisReadModel;
  chartType: ChartType;
  dataLabelOptions: ChartDataLabelOptionsReadModel;
  dataLabels: boolean;
  emptyReason?: ChartEmptyReason;
  legend: ChartLegendReadModel;
  legendItems: readonly ChartLegendItemReadModel[];
  series: readonly ChartSeriesReadModel[];
  showCategoryAxis: boolean;
  showGridlines: boolean;
  showLegend: boolean;
  showTitle: boolean;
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

export interface ChartAreaRenderReadModel extends ChartRenderReadModelBase {
  areaSeries: readonly ChartAreaSeriesReadModel[];
  kind: "area";
}

export interface ChartComboRenderReadModel extends ChartRenderReadModelBase {
  areaSeries: readonly ChartAreaSeriesReadModel[];
  barGroups: readonly ChartColumnGroupReadModel[];
  columnGroups: readonly ChartColumnGroupReadModel[];
  kind: "combo";
  lineSeries: readonly ChartLineSeriesReadModel[];
  orientation: "horizontal" | "vertical";
  primaryXAxis?: ChartValueAxisReadModel;
  scatterSeries: readonly ChartScatterSeriesReadModel[];
  secondaryCategoryAxis?: ChartCategoryAxisReadModel;
  secondaryXAxis?: ChartValueAxisReadModel;
  secondaryValueAxis?: ChartValueAxisReadModel;
}

export interface ChartPieRenderReadModel extends ChartRenderReadModelBase {
  kind: "pie";
  slices: readonly ChartPieSliceReadModel[];
}

export interface ChartDoughnutRenderReadModel extends ChartRenderReadModelBase {
  innerRadiusRatio: number;
  kind: "doughnut";
  slices: readonly ChartPieSliceReadModel[];
}

export interface ChartScatterRenderReadModel extends ChartRenderReadModelBase {
  kind: "scatter";
  scatterSeries: readonly ChartScatterSeriesReadModel[];
  xAxis: ChartValueAxisReadModel;
}

export interface ChartBubbleRenderReadModel extends ChartRenderReadModelBase {
  bubbleSeries: readonly ChartBubbleSeriesReadModel[];
  kind: "bubble";
  xAxis: ChartValueAxisReadModel;
}

export interface ChartUnsupportedRenderReadModel extends ChartRenderReadModelBase {
  kind: "unsupported";
}

export type ChartRenderViewModel =
  | ChartAreaRenderReadModel
  | ChartBarRenderReadModel
  | ChartBubbleRenderReadModel
  | ChartColumnRenderReadModel
  | ChartComboRenderReadModel
  | ChartDoughnutRenderReadModel
  | ChartLineRenderReadModel
  | ChartPieRenderReadModel
  | ChartScatterRenderReadModel
  | ChartUnsupportedRenderReadModel;

/** @deprecated Use ChartRenderViewModel. */
export type ChartRenderReadModel = ChartRenderViewModel;

/** Source metadata is optional: rendering consumes resolved categories/series. */
export type ChartRenderData = Omit<ResolvedChartData, "source"> & {source?: ResolvedChartData["source"]};

export interface ChartRenderViewModelInput {
  chart?: ChartSheetObjectSpec;
  data: ChartRenderData | null;
  fallbackTitle: string;
  formatAxisValue?: (value: number, numberFormat: string) => string;
  formatValue?: (value: number) => string;
}

/** @deprecated Use ChartRenderViewModelInput. */
export type ChartRenderReadModelInput = ChartRenderViewModelInput;

interface ChartDataLabelDatum {
  categoryName: string;
  percentage?: number;
  seriesName: string;
  value: number;
}

export function createChartRenderViewModel({
  chart,
  data,
  fallbackTitle,
  formatAxisValue,
  formatValue,
}: ChartRenderViewModelInput): ChartRenderViewModel {
  const spec = normalizeChartSpec(chart);
  const title = spec.title?.trim() || fallbackTitle;
  const chartType = spec.type ?? "column";
  const blankCellMode = spec.dataOptions?.blankCellMode ?? "gap";
  const showLegend = spec.showLegend ?? true;
  const legend: ChartLegendReadModel = {
    overlay: spec.legend?.overlay ?? false,
    position: spec.legend?.position ?? "right",
  };
  const formatLabel = formatValue ?? formatAxisTickLabel;
  const dataLabelOptions = createDataLabelOptions(spec.dataLabelOptions);
  const formatDataLabelValue = dataLabelOptions.numberFormat
    ? (value: number) => formatAxisValue?.(value, dataLabelOptions.numberFormat!)
      ?? formatNumericForDisplay(
        { kind: "number", value },
        dataLabelOptions.numberFormat,
      )
    : formatLabel;
  const formatDataLabelPercentage = dataLabelOptions.numberFormat
    ? formatDataLabelValue
    : (value: number) => `${Number((value * 100).toFixed(1))}%`;
  const formatDataLabel = (datum: ChartDataLabelDatum) => createDataLabelText(
    datum,
    dataLabelOptions,
    formatDataLabelValue,
    formatDataLabelPercentage,
  );
  const createAxisFormatter = (
    axis: ChartAxisSpec | undefined,
    fallback: (value: number) => string,
  ) => axis?.numberFormat
    ? (value: number) => formatAxisValue?.(value, axis.numberFormat!)
      ?? formatNumericForDisplay({ kind: "number", value }, axis.numberFormat)
    : fallback;
  const categories = [...(data?.categories ?? [])];
  const categoryIndexes = data?.categoryIndexes ?? categories.map((_, index) => index);
  const categoryAxis = createCategoryAxis(
    categories,
    spec.axes?.primaryCategory,
    chartType === "bar" ? "left" : "bottom",
  );
  const resolvedSeries = chartType === "pie"
    ? (data?.series ?? []).slice(0, 1)
    : data?.series ?? [];
  const baseSeries = resolvedSeries.map((item, index) => {
    const seriesBlankCellMode = chartType === "bubble" ? "gap" : blankCellMode;
    const sourceIndex = item.sourceIndex ?? index;
    const presentation = resolveChartSeriesPresentation(spec, item, index);
    const presentationIndex = presentation.index;
    const presentationSpec = presentation.spec;
    const combination = normalizeChartSeriesCombination(chartType, {
      ...(item.axisGroup ? { axisGroup: item.axisGroup } : {}),
      ...(item.chartType ? { chartType: item.chartType } : {}),
      sourceIndex,
    });
    const xBlankCellMode = (combination.chartType ?? chartType) === "scatter"
      ? "gap"
      : seriesBlankCellMode;
    const style = mergeChartSeriesStyles(
      spec.seriesStyles?.[presentationIndex ?? sourceIndex],
      presentationSpec?.style,
    );
    const color = getChartSeriesColorFromSpec(
      spec,
      item,
      presentationIndex ?? index,
      style,
      presentationSpec,
    );
    return {
      ...(combination.axisGroup ? { axisGroup: combination.axisGroup } : {}),
      ...(item.bubbleSizes
        ? { bubbleSizes: item.bubbleSizes.map((value) => normalizeChartValue(value, seriesBlankCellMode)) }
        : {}),
      ...(combination.chartType ? { chartType: combination.chartType } : {}),
      color,
      index,
      name: item.name,
      ...(item.pointIndexes ? { pointIndexes: item.pointIndexes } : {}),
      rawStyle: style,
      values: item.values.map((value) => normalizeChartValue(value, seriesBlankCellMode)),
      ...(item.xValues
        ? { xValues: item.xValues.map((value) => normalizeChartValue(value, xBlankCellMode)) }
        : {}),
    };
  });
  const series: ChartSeriesReadModel[] = baseSeries.map((item) => {
    const seriesType = getComboSeriesType(chartType, item) ?? chartType;
    const { rawStyle, ...seriesItem } = item;
    return {
      ...seriesItem,
      style: createSeriesStyleReadModel(item.color, rawStyle, seriesType),
    };
  });
  const comboSeriesTypes = series.map((item) => getComboSeriesType(chartType, item));
  const isCombo = isComboChartType(chartType) && series.some((item, index) => (
    (item.axisGroup ?? "primary") === "secondary"
    || comboSeriesTypes[index] !== chartType
  ));
  const primarySeries = isCombo
    ? series.filter((item) => (item.axisGroup ?? "primary") === "primary")
    : series;
  const secondarySeries = isCombo
    ? series.filter((item) => item.axisGroup === "secondary")
    : [];
  const hasScatterComboSeries = comboSeriesTypes.some((type) => type === "scatter");
  const primaryAxisSeries = chartType === "bubble"
    ? filterBubbleAxisSeries(
        primarySeries,
        categories.length,
        spec.axes?.primaryCategory,
        spec.axes?.primaryValue,
      )
    : filterScatterValueAxisSeries(
        primarySeries,
        chartType,
        spec.axes?.primaryCategory,
      );
  const valueAxis = createValueAxis(
    primaryAxisSeries,
    createAxisFormatter(spec.axes?.primaryValue, formatLabel),
    spec.axes?.primaryValue,
  );
  const secondaryValueAxis = secondarySeries.length > 0
    ? createValueAxis(
        filterScatterValueAxisSeries(
          secondarySeries,
          chartType,
          spec.axes?.secondaryCategory,
        ),
        createAxisFormatter(spec.axes?.secondaryValue, formatLabel),
        spec.axes?.secondaryValue,
      )
    : undefined;
  const secondaryCategoryAxis = !hasScatterComboSeries
    && secondarySeries.length > 0
    && spec.axes?.secondaryCategory
    ? createCategoryAxis(
        categories,
        spec.axes.secondaryCategory,
        chartType === "bar" ? "right" : "top",
      )
    : undefined;
  const getSeriesValueAxis = (item: ChartSeriesReadModel) => (
    item.axisGroup === "secondary" && secondaryValueAxis
      ? secondaryValueAxis
      : valueAxis
  );
  const getSeriesCategoryAxis = (item: ChartSeriesReadModel) => (
    item.axisGroup === "secondary" && secondaryCategoryAxis
      ? secondaryCategoryAxis
      : categoryAxis
  );
  const circularSlices = chartType === "pie"
    ? createPieSlices(
        categories,
        categoryIndexes,
        series.slice(0, 1),
        0,
        1,
        spec.categoryStyles,
        spec.style?.palette,
        formatLabel,
        dataLabelOptions.position,
        formatDataLabel,
      )
    : chartType === "doughnut"
      ? createDoughnutSlices(
          categories,
          categoryIndexes,
          series,
          spec.categoryStyles,
          spec.style?.palette,
          formatLabel,
          dataLabelOptions.position,
          formatDataLabel,
        )
      : [];
  const bubble = chartType === "bubble"
    ? createBubbleSeries(
        categories,
        categoryIndexes,
        series,
        valueAxis,
        formatLabel,
        spec.axes?.primaryCategory,
        createAxisFormatter(spec.axes?.primaryCategory, formatAxisTickLabel),
        formatDataLabel,
      )
    : null;
  const hasMissingBubbleMapping = chartType === "bubble" && series.some((item) => (
    !item.xValues || !item.bubbleSizes
  ));
  const commonEmptyReason = getEmptyReason(data, categories, series);
  const emptyReason = commonEmptyReason ?? (
    (chartType === "pie" || chartType === "doughnut") && circularSlices.length === 0
      ? "missingValues"
      : undefined
  ) ?? (
    bubble && bubble.series.every((item) => item.points.length === 0)
      ? hasMissingBubbleMapping
        ? "missingBubbleMapping"
        : "missingValues"
      : undefined
  );
  const renderEmptyReason = isSupportedChartRenderType(chartType)
    ? emptyReason
    : "unsupportedChartType";
  const legendItems: ChartLegendItemReadModel[] = chartType === "pie" || chartType === "doughnut"
    ? circularSlices.filter((slice, index, slices) => (
        slices.findIndex((candidate) => candidate.categoryIndex === slice.categoryIndex) === index
      )).map((slice) => ({
        categoryIndex: slice.categoryIndex,
        color: slice.color,
        name: slice.categoryName,
        seriesIndex: slice.seriesIndex,
      }))
    : series.map((item) => ({
        color: getSeriesLegendColor(chartType, item),
        name: item.name,
        seriesIndex: item.index,
      }));
  const baseModel = {
    blankCellMode,
    categories,
    categoryAxis,
    chartType,
    dataLabelOptions,
    dataLabels: spec.dataLabels ?? false,
    emptyReason: renderEmptyReason,
    legend,
    legendItems: !renderEmptyReason && showLegend ? legendItems : [],
    series,
    showCategoryAxis: spec.showCategoryAxis ?? true,
    showGridlines: spec.showGridlines ?? true,
    showLegend,
    showTitle: spec.showTitle ?? true,
    showValueAxis: spec.showValueAxis ?? true,
    status: renderEmptyReason ? "empty" as const : "ready" as const,
    title,
    valueAxis,
  };

  if (isCombo) {
    const barSeries = series.filter((_, index) => comboSeriesTypes[index] === "bar");
    const columnSeries = series.filter((_, index) => comboSeriesTypes[index] === "column");
    const lineSeries = series.filter((_, index) => comboSeriesTypes[index] === "line");
    const areaSeries = series.filter((_, index) => comboSeriesTypes[index] === "area");
    const scatterSeries = series.filter((_, index) => comboSeriesTypes[index] === "scatter");
    const primaryScatter = chartType === "scatter"
      ? createScatterSeries(
          categories,
          categoryIndexes,
          scatterSeries.filter((item) => (item.axisGroup ?? "primary") === "primary"),
          valueAxis,
          formatLabel,
          spec.axes?.primaryCategory,
          createAxisFormatter(spec.axes?.primaryCategory, formatAxisTickLabel),
          formatDataLabel,
          blankCellMode,
        )
      : null;
    const secondaryScatterSeries = scatterSeries.filter((item) => item.axisGroup === "secondary");
    const secondaryScatter = secondaryScatterSeries.length > 0
      ? createScatterSeries(
          categories,
          categoryIndexes,
          secondaryScatterSeries,
          secondaryValueAxis ?? valueAxis,
          formatLabel,
          spec.axes?.secondaryCategory,
          createAxisFormatter(spec.axes?.secondaryCategory, formatAxisTickLabel),
          formatDataLabel,
          blankCellMode,
        )
      : null;
    return {
      ...baseModel,
      areaSeries: chartType === "bar"
        ? []
        : createAreaSeries(
            createLineSeries(
              categories,
              areaSeries,
              getSeriesValueAxis,
              getSeriesCategoryAxis,
              formatLabel,
              formatDataLabel,
              blankCellMode,
            ),
            blankCellMode,
          ),
      barGroups: createBarGroups(
        categories,
        barSeries,
        getSeriesValueAxis,
        getSeriesCategoryAxis,
        formatLabel,
        formatDataLabel,
      ),
      columnGroups: createBarGroups(
        categories,
        columnSeries,
        getSeriesValueAxis,
        getSeriesCategoryAxis,
        formatLabel,
        formatDataLabel,
      ),
      kind: "combo",
      lineSeries: chartType === "bar"
        ? createHorizontalLineSeries(
            categories,
            lineSeries,
            getSeriesValueAxis,
            getSeriesCategoryAxis,
            formatLabel,
            formatDataLabel,
            blankCellMode,
          )
        : createLineSeries(
            categories,
            lineSeries,
            getSeriesValueAxis,
            getSeriesCategoryAxis,
            formatLabel,
            formatDataLabel,
            blankCellMode,
          ),
      orientation: chartType === "bar" ? "horizontal" : "vertical",
      ...(primaryScatter ? { primaryXAxis: primaryScatter.xAxis } : {}),
      scatterSeries: [
        ...(primaryScatter?.series ?? []),
        ...(secondaryScatter?.series ?? []),
      ].sort((a, b) => a.index - b.index),
      ...(secondaryCategoryAxis ? { secondaryCategoryAxis } : {}),
      ...(secondaryScatter ? { secondaryXAxis: secondaryScatter.xAxis } : {}),
      ...(secondaryValueAxis ? { secondaryValueAxis } : {}),
    };
  }

  switch (chartType) {
    case "bar":
      return {
        ...baseModel,
        barGroups: createBarGroups(
          categories,
          series,
          () => valueAxis,
          () => categoryAxis,
          formatLabel,
          formatDataLabel,
        ),
        kind: "bar",
      };
    case "line":
      return {
        ...baseModel,
        kind: "line",
        lineSeries: createLineSeries(
          categories,
          series,
          () => valueAxis,
          undefined,
          formatLabel,
          formatDataLabel,
          blankCellMode,
        ),
      };
    case "area":
      return {
        ...baseModel,
        areaSeries: createAreaSeries(
          createLineSeries(
            categories,
            series,
            () => valueAxis,
            undefined,
            formatLabel,
            formatDataLabel,
            blankCellMode,
          ),
          blankCellMode,
        ),
        kind: "area",
      };
    case "pie":
      return {
        ...baseModel,
        kind: "pie",
        slices: circularSlices,
      };
    case "doughnut":
      return {
        ...baseModel,
        innerRadiusRatio: DOUGHNUT_INNER_RADIUS_RATIO,
        kind: "doughnut",
        slices: circularSlices,
      };
    case "scatter": {
      const scatter = createScatterSeries(
        categories,
        categoryIndexes,
        series,
        valueAxis,
        formatLabel,
        spec.axes?.primaryCategory,
        createAxisFormatter(spec.axes?.primaryCategory, formatAxisTickLabel),
        formatDataLabel,
        blankCellMode,
      );
      return {
        ...baseModel,
        kind: "scatter",
        scatterSeries: scatter.series,
        xAxis: scatter.xAxis,
      };
    }
    case "bubble":
      return {
        ...baseModel,
        bubbleSeries: bubble?.series ?? [],
        kind: "bubble",
        xAxis: bubble?.xAxis ?? createNumericAxis([], formatAxisTickLabel),
      };
    case "column":
      return {
        ...baseModel,
        columnGroups: createBarGroups(
          categories,
          series,
          () => valueAxis,
          () => categoryAxis,
          formatLabel,
          formatDataLabel,
        ),
        kind: "column",
      };
  }
}

/** @deprecated Use createChartRenderViewModel. */
export const createChartRenderReadModel = createChartRenderViewModel;

const COMBO_CHART_TYPES = new Set<ChartType>(["column", "bar", "line", "area", "scatter"]);

function isComboChartType(
  type: ChartType,
): type is "area" | "bar" | "column" | "line" | "scatter" {
  return COMBO_CHART_TYPES.has(type);
}

function getComboSeriesType(
  chartType: ChartType,
  series: Pick<ChartSeriesReadModel, "axisGroup" | "chartType">,
): "area" | "bar" | "column" | "line" | "scatter" | null {
  if (!isComboChartType(chartType)) return null;
  const normalized = normalizeChartSeriesCombination(chartType, series);
  return (normalized.chartType ?? chartType) as
    "area" | "bar" | "column" | "line" | "scatter";
}

export function mergeChartSeriesStyles(
  legacy: ChartSeriesStyle | undefined,
  current: ChartSeriesStyle | undefined,
): ChartSeriesStyle | undefined {
  if (!legacy) return current;
  if (!current) return legacy;
  const marker = legacy.marker || current.marker
    ? {
        ...legacy.marker,
        ...current.marker,
        ...(legacy.marker?.fill || current.marker?.fill
          ? { fill: { ...legacy.marker?.fill, ...current.marker?.fill } }
          : {}),
        ...(legacy.marker?.line || current.marker?.line
          ? { line: { ...legacy.marker?.line, ...current.marker?.line } }
          : {}),
      }
    : undefined;
  return {
    ...legacy,
    ...current,
    ...(legacy.fill || current.fill ? { fill: { ...legacy.fill, ...current.fill } } : {}),
    ...(legacy.line || current.line ? { line: { ...legacy.line, ...current.line } } : {}),
    ...(marker ? { marker } : {}),
  };
}

function createSeriesStyleReadModel(
  color: string,
  style: ChartSeriesStyle | undefined,
  seriesType: ChartType,
): ChartSeriesStyleReadModel {
  const lineDash = style?.line?.dash ?? "solid";
  const lineWidth = style?.line?.width ?? 1.5;
  const markerShape = style?.marker?.shape === "automatic" || !style?.marker?.shape
    ? "circle"
    : style.marker.shape;
  const markerLineDash = style?.marker?.line?.dash ?? "solid";
  const markerLineWidth = style?.marker?.line?.width ?? 1;
  const defaultFillOpacity = seriesType === "area" ? 0.24 : seriesType === "bubble" ? 0.72 : 1;
  const lineVisible = Boolean(style?.line)
    || seriesType === "line"
    || seriesType === "area"
    || seriesType === "bubble";
  const markerVisibleByType = seriesType === "line"
    || seriesType === "area"
    || seriesType === "scatter";
  return {
    fill: {
      color: style?.fill?.color ?? style?.color ?? color,
      opacity: style?.fill?.transparency === undefined
        ? defaultFillOpacity
        : toOpacity(style.fill.transparency),
    },
    line: {
      color: style?.line?.color ?? style?.color ?? color,
      dash: lineDash,
      ...(createLineDashArray(lineDash, lineWidth)
        ? { dashArray: createLineDashArray(lineDash, lineWidth) }
        : {}),
      opacity: toOpacity(style?.line?.transparency),
      visible: lineVisible,
      width: lineWidth,
    },
    marker: {
      fill: {
        color: style?.marker?.fill?.color ?? style?.color ?? color,
        opacity: toOpacity(style?.marker?.fill?.transparency),
      },
      line: {
        color: style?.marker?.line?.color ?? DEFAULT_CHART_MARKER_LINE_COLOR,
        dash: markerLineDash,
        ...(createLineDashArray(markerLineDash, markerLineWidth)
          ? { dashArray: createLineDashArray(markerLineDash, markerLineWidth) }
          : {}),
        opacity: toOpacity(style?.marker?.line?.transparency),
        visible: markerShape !== "none",
        width: markerLineWidth,
      },
      shape: markerShape,
      size: clampValue(style?.marker?.size ?? 8, 2, 32),
      visible: markerVisibleByType && markerShape !== "none",
    },
  };
}

function createLineDashArray(
  dash: ChartLineDashStyle,
  width: number,
): string | undefined {
  const unit = Math.max(1, width);
  switch (dash) {
    case "dash":
      return `${formatStyleNumber(unit * 4)} ${formatStyleNumber(unit * 2)}`;
    case "dot":
      return `${formatStyleNumber(unit)} ${formatStyleNumber(unit * 2)}`;
    case "dashDot":
      return [
        unit * 4,
        unit * 2,
        unit,
        unit * 2,
      ].map(formatStyleNumber).join(" ");
    case "longDash":
      return `${formatStyleNumber(unit * 8)} ${formatStyleNumber(unit * 3)}`;
    case "solid":
    default:
      return undefined;
  }
}

function formatStyleNumber(value: number): string {
  return Number(value.toFixed(2)).toString();
}

function toOpacity(transparency: number | undefined): number {
  return transparency === undefined
    ? 1
    : Number((1 - clampValue(transparency, 0, 1)).toFixed(4));
}

function getSeriesLegendColor(chartType: ChartType, series: ChartSeriesReadModel): string {
  const seriesType = getComboSeriesType(chartType, series) ?? chartType;
  if (seriesType === "line") return series.style.line.color;
  if (seriesType === "scatter") return series.style.marker.fill.color;
  return series.style.fill.color;
}

export function getChartCategoryColor(
  categoryStyles: readonly (ChartSeriesStyle | undefined)[] | undefined,
  categoryIndex: number,
  palette?: readonly string[],
): string {
  return categoryStyles?.[categoryIndex]?.color
    ?? categoryStyles?.[categoryIndex]?.fill?.color
    ?? palette?.[categoryIndex % palette.length]
    ?? DEFAULT_CHART_SERIES_COLORS[categoryIndex % DEFAULT_CHART_SERIES_COLORS.length];
}

export function getChartSeriesColor(
  chart: ChartSheetObjectSpec | undefined,
  series: ResolvedChartSeries,
  index: number,
): string {
  const spec = normalizeChartSpec(chart);
  const sourceIndex = series.sourceIndex ?? index;
  const presentation = resolveChartSeriesPresentation(spec, series, index);
  const presentationIndex = presentation.index;
  const presentationSpec = presentation.spec;
  const style = mergeChartSeriesStyles(
    spec.seriesStyles?.[presentationIndex ?? sourceIndex],
    presentationSpec?.style,
  );
  return getChartSeriesColorFromSpec(
    spec,
    series,
    presentationIndex ?? index,
    style,
    presentationSpec,
  );
}

function resolveChartSeriesPresentation(
  spec: ChartSheetObjectSpec,
  series: ResolvedChartSeries,
  visibleIndex: number,
): { index?: number; spec?: ChartSeriesSpec } {
  if (series.semanticKey) {
    const semanticIndex = spec.series?.findIndex((candidate) => (
      candidate.semanticKey === series.semanticKey
    )) ?? -1;
    if (semanticIndex >= 0) {
      return { index: semanticIndex, spec: spec.series?.[semanticIndex] };
    }
  }

  if (series.presentationIndex !== undefined) {
    const candidate = spec.series?.[series.presentationIndex];
    if (!series.semanticKey || !candidate?.semanticKey) {
      return { index: series.presentationIndex, spec: candidate };
    }
  }

  if (series.sourceIndex !== undefined) {
    const legacyIndex = spec.series?.findIndex((candidate) => (
      candidate.sourceIndex === series.sourceIndex
      && (!series.semanticKey || candidate.semanticKey === undefined)
    )) ?? -1;
    if (legacyIndex >= 0) {
      return { index: legacyIndex, spec: spec.series?.[legacyIndex] };
    }
  } else {
    const candidate = spec.series?.[visibleIndex];
    if (!series.semanticKey || !candidate?.semanticKey) {
      return { index: visibleIndex, spec: candidate };
    }
  }

  return {
    index: series.presentationIndex ?? series.sourceIndex ?? visibleIndex,
  };
}

export function isSupportedChartRenderType(type: ChartType): boolean {
  return SUPPORTED_CHART_RENDER_TYPES.includes(type as (typeof SUPPORTED_CHART_RENDER_TYPES)[number]);
}

function getChartSeriesColorFromSpec(
  spec: ChartSheetObjectSpec,
  series: ResolvedChartSeries,
  index: number,
  style: ChartSeriesStyle | undefined,
  presentationSpec: ChartSeriesSpec | undefined,
): string {
  return getChartPresentationColor(index, series.color ?? presentationSpec?.color, style, spec.style?.palette);
}

/** Effective color shared by rendering and retained-series authoring. */
export function getChartPresentationColor(index: number, color: string | undefined,
  style: ChartSeriesStyle | undefined, palette?: readonly string[]): string {
  return color ?? style?.color ?? style?.fill?.color ?? style?.line?.color
    ?? palette?.[index % palette.length] ?? DEFAULT_CHART_SERIES_COLORS[index % DEFAULT_CHART_SERIES_COLORS.length];
}

function createDataLabelOptions(
  options: ChartDataLabelsSpec | undefined,
): ChartDataLabelOptionsReadModel {
  return {
    ...(options?.numberFormat ? { numberFormat: options.numberFormat } : {}),
    position: options?.position ?? "auto",
    separator: options?.separator ?? ", ",
    showCategoryName: options?.showCategoryName ?? false,
    showLegendKey: options?.showLegendKey ?? false,
    showPercentage: options?.showPercentage ?? false,
    showSeriesName: options?.showSeriesName ?? false,
    showValue: options?.showValue ?? true,
  };
}

function createDataLabelText(
  datum: ChartDataLabelDatum,
  options: ChartDataLabelOptionsReadModel,
  formatValue: (value: number) => string,
  formatPercentage: (value: number) => string,
): string {
  const parts: string[] = [];
  if (options.showSeriesName) parts.push(datum.seriesName);
  if (options.showCategoryName) parts.push(datum.categoryName);
  if (options.showValue) parts.push(formatValue(datum.value));
  if (options.showPercentage && datum.percentage !== undefined) {
    parts.push(formatPercentage(datum.percentage));
  }
  return parts.join(options.separator);
}

function getEmptyReason(
  data: ChartRenderData | null,
  categories: readonly string[],
  series: readonly ChartSeriesReadModel[],
): ChartEmptyReason | undefined {
  if (!data) return "missingData";
  if (categories.length === 0) return "missingCategories";
  if (series.length === 0) return "missingSeries";
  if (!series.some((item) => item.values.some((value) => value !== null))) return "missingValues";
  return undefined;
}

function createCategoryAxis(
  categories: readonly string[],
  axis: ChartAxisSpec | undefined,
  defaultPosition: "bottom" | "left" | "right" | "top",
): ChartCategoryAxisReadModel {
  const reverse = axis?.reverse ?? false;
  const usesHorizontalPlacement = defaultPosition === "top" || defaultPosition === "bottom";
  const position = usesHorizontalPlacement
    ? axis?.position === "top" || axis?.position === "bottom"
      ? axis.position
      : defaultPosition
    : axis?.position === "left" || axis?.position === "right"
      ? axis.position
      : defaultPosition;
  return {
    labelRotation: axis?.labelRotation ?? 0,
    labels: categories.map((label, categoryIndex) => {
      const ratio = getCategoryBandCenterRatio(categoryIndex, categories.length, reverse);
      return {
        categoryIndex,
        label,
        xRatio: ratio,
        yRatio: ratio,
      };
    }),
    position,
    reverse,
  };
}

function getCategoryBandCenterRatio(
  categoryIndex: number,
  categoryCount: number,
  reverse: boolean,
): number {
  const count = Math.max(1, categoryCount);
  const visualIndex = reverse ? count - categoryIndex - 1 : categoryIndex;
  return normalizeTickValue((visualIndex + 0.5) / count);
}

function createValueAxis(
  series: readonly ChartSeriesReadModel[],
  formatLabel: (value: number) => string,
  axis: ChartAxisSpec | undefined,
): ChartValueAxisReadModel {
  const values = series.flatMap((item) => item.values)
    .filter((value): value is number => value !== null);
  return createNumericAxis(values, formatLabel, axis);
}

function createNumericAxis(
  values: readonly number[],
  formatLabel: (value: number) => string,
  axis?: ChartAxisSpec,
): ChartValueAxisReadModel {
  if (axis?.logarithmic) {
    return createLogarithmicAxis(values, formatLabel, axis);
  }

  const domain = createValueAxisDomain(values);
  let requestedMin = axis?.minimum;
  let requestedMax = axis?.maximum;
  let rawMin = requestedMin ?? domain.min;
  let rawMax = requestedMax ?? domain.max;
  if (rawMax <= rawMin) {
    if (requestedMin !== undefined && requestedMax === undefined) {
      rawMax = rawMin + 1;
    } else if (requestedMax !== undefined && requestedMin === undefined) {
      rawMin = rawMax - 1;
    } else {
      requestedMin = undefined;
      requestedMax = undefined;
      rawMin = domain.min;
      rawMax = domain.max;
    }
  }
  const rawSpan = rawMax - rawMin || 1;
  const requestedStep = axis?.majorUnit;
  const step = requestedStep && rawSpan / requestedStep <= 100
    ? requestedStep
    : getNiceTickStep(Math.abs(rawSpan));
  const min = normalizeTickValue(
    requestedMin ?? Math.floor(Math.min(rawMin, rawMax) / step) * step,
  );
  const max = normalizeTickValue(
    requestedMax ?? Math.ceil(Math.max(rawMin, rawMax) / step) * step,
  );
  const span = max - min || 1;
  const crossingValue = resolveAxisCrossingValue(axis?.crossesAt, min, max, false);
  const crossingRatio = normalizeLinearAxisValue(crossingValue, min, span);
  return {
    baseline: crossingValue,
    baselineRatio: crossingRatio,
    baselineXRatio: crossingRatio,
    baselineYRatio: 1 - crossingRatio,
    crossingRatio,
    crossingValue,
    crossingXRatio: crossingRatio,
    crossingYRatio: 1 - crossingRatio,
    invalidValueCount: 0,
    logBase: axis?.logBase ?? 10,
    max,
    min,
    ...(axis?.numberFormat ? { numberFormat: axis.numberFormat } : {}),
    positiveSpan: Math.max(1, max),
    scale: "linear",
    span,
    ticks: createLinearAxisTicks(min, max, step, span, crossingValue, formatLabel),
  };
}

function createLogarithmicAxis(
  values: readonly number[],
  formatLabel: (value: number) => string,
  axis: ChartAxisSpec,
): ChartValueAxisReadModel {
  const logBase = axis.logBase && axis.logBase > 1 ? axis.logBase : 10;
  const positiveValues = values.filter((value) => value > 0);
  const invalidValueCount = values.length - positiveValues.length;
  const domainMin = positiveValues.length > 0 ? Math.min(...positiveValues) : 1;
  const domainMax = positiveValues.length > 0 ? Math.max(...positiveValues) : logBase;
  let requestedMin = axis.minimum && axis.minimum > 0 ? axis.minimum : undefined;
  let requestedMax = axis.maximum && axis.maximum > 0 ? axis.maximum : undefined;
  let rawMin = requestedMin ?? domainMin;
  let rawMax = requestedMax ?? domainMax;
  if (rawMax <= rawMin) {
    if (requestedMin !== undefined && requestedMax === undefined) {
      rawMax = rawMin * logBase;
    } else if (requestedMax !== undefined && requestedMin === undefined) {
      rawMin = rawMax / logBase;
    } else {
      requestedMin = undefined;
      requestedMax = undefined;
      rawMin = domainMin;
      rawMax = domainMax > domainMin ? domainMax : domainMin * logBase;
    }
  }
  const min = requestedMin ?? normalizeLogTickValue(
    Math.pow(logBase, Math.floor(logarithm(rawMin, logBase))),
  );
  let max = requestedMax ?? normalizeLogTickValue(
    Math.pow(logBase, Math.ceil(logarithm(rawMax, logBase))),
  );
  if (!(max > min)) max = normalizeLogTickValue(min * logBase);
  const span = max - min;
  const crossingValue = resolveAxisCrossingValue(axis.crossesAt, min, max, true);
  const crossingRatio = normalizeLogarithmicAxisValue(crossingValue, min, max, logBase);
  return {
    baseline: crossingValue,
    baselineRatio: crossingRatio,
    baselineXRatio: crossingRatio,
    baselineYRatio: 1 - crossingRatio,
    crossingRatio,
    crossingValue,
    crossingXRatio: crossingRatio,
    crossingYRatio: 1 - crossingRatio,
    invalidValueCount,
    logBase,
    max,
    min,
    ...(axis.numberFormat ? { numberFormat: axis.numberFormat } : {}),
    positiveSpan: Math.max(1, max),
    scale: "logarithmic",
    span,
    ticks: createLogarithmicAxisTicks(
      min,
      max,
      logBase,
      crossingValue,
      formatLabel,
    ),
  };
}

function resolveAxisCrossingValue(
  crossesAt: ChartAxisSpec["crossesAt"],
  min: number,
  max: number,
  logarithmic: boolean,
): number {
  if (typeof crossesAt === "number") {
    return logarithmic && crossesAt <= 0 ? min : clampValue(crossesAt, min, max);
  }
  switch (crossesAt) {
    case "maximum":
      return max;
    case "minimum":
      return min;
    case "zero":
      return logarithmic ? min : clampValue(0, min, max);
    case "auto":
    default:
      return logarithmic ? min : clampValue(0, min, max);
  }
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
  getValueAxis: (series: ChartSeriesReadModel) => ChartValueAxisReadModel,
  getCategoryAxis: (series: ChartSeriesReadModel) => ChartCategoryAxisReadModel,
  formatLabel: (value: number) => string,
  formatDataLabel: (datum: ChartDataLabelDatum) => string,
): ChartColumnGroupReadModel[] {
  const categoryWidthRatio = 1 / Math.max(1, categories.length);
  const groupWidthRatio = categoryWidthRatio * 0.72;
  const seriesSlotWidthRatio = groupWidthRatio / Math.max(1, series.length);
  const columnWidthRatio = seriesSlotWidthRatio * 0.82;
  return categories.map((categoryName, categoryIndex): ChartColumnGroupReadModel => ({
    bars: series.map((item, seriesPosition): ChartColumnBarReadModel => {
      const valueAxis = getValueAxis(item);
      const categoryAxis = getCategoryAxis(item);
      const visualCategoryIndex = categoryAxis.reverse
        ? categories.length - categoryIndex - 1
        : categoryIndex;
      const value = getRenderableAxisValue(item.values[categoryIndex] ?? null, valueAxis);
      const valueRatio = value === null
        ? valueAxis.baselineRatio
        : normalizeAxisValue(value, valueAxis);
      const valueYRatio = 1 - valueRatio;
      const heightRatio = value === null
        ? 0
        : Math.abs(valueYRatio - valueAxis.baselineYRatio);
      const widthRatio = value === null
        ? 0
        : Math.abs(valueRatio - valueAxis.baselineXRatio);
      return {
        axisGroup: item.axisGroup ?? "primary",
        categoryIndex,
        categoryName,
        color: item.color,
        columnLeftRatio: normalizeTickValue(
          visualCategoryIndex * categoryWidthRatio
          + (categoryWidthRatio - groupWidthRatio) / 2
          + seriesPosition * seriesSlotWidthRatio
          + (seriesSlotWidthRatio - columnWidthRatio) / 2
        ),
        columnWidthRatio: normalizeTickValue(columnWidthRatio),
        dataLabelText: value === null ? "" : formatDataLabel({
          categoryName,
          seriesName: item.name,
          value,
        }),
        direction: getValueDirection(value, valueAxis.baseline),
        heightRatio,
        leftRatio: Math.min(valueRatio, valueAxis.baselineXRatio),
        seriesIndex: item.index,
        seriesName: item.name,
        style: item.style,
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
  getValueAxis: (series: ChartSeriesReadModel) => ChartValueAxisReadModel,
  getCategoryAxis: ((series: ChartSeriesReadModel) => ChartCategoryAxisReadModel) | undefined,
  formatLabel: (value: number) => string,
  formatDataLabel: (datum: ChartDataLabelDatum) => string,
  blankCellMode: ChartBlankCellMode,
): ChartLineSeriesReadModel[] {
  const denominator = Math.max(1, categories.length - 1);
  return series.map((item): ChartLineSeriesReadModel => {
    const valueAxis = getValueAxis(item);
    const categoryAxis = getCategoryAxis?.(item);
    const points = categories.map((categoryName, categoryIndex): ChartLinePointReadModel => {
      const value = getRenderableAxisValue(item.values[categoryIndex] ?? null, valueAxis);
      return {
        categoryIndex,
        categoryName,
        dataLabelText: value === null ? "" : formatDataLabel({
          categoryName,
          seriesName: item.name,
          value,
        }),
        value,
        valueLabel: value === null ? "" : formatLabel(value),
        xRatio: categoryAxis
          ? getCategoryBandCenterRatio(categoryIndex, categories.length, categoryAxis.reverse)
          : categories.length === 1 ? 0.5 : categoryIndex / denominator,
        yRatio: value === null
          ? valueAxis.baselineYRatio
          : 1 - normalizeAxisValue(value, valueAxis),
      };
    });
    return {
      axisGroup: item.axisGroup ?? "primary",
      baselineXRatio: valueAxis.baselineXRatio,
      baselineYRatio: valueAxis.baselineYRatio,
      color: item.color,
      index: item.index,
      name: item.name,
      points,
      segments: createLinePathSegments(points, blankCellMode),
      style: item.style,
    };
  });
}

function createHorizontalLineSeries(
  categories: readonly string[],
  series: readonly ChartSeriesReadModel[],
  getValueAxis: (series: ChartSeriesReadModel) => ChartValueAxisReadModel,
  getCategoryAxis: (series: ChartSeriesReadModel) => ChartCategoryAxisReadModel,
  formatLabel: (value: number) => string,
  formatDataLabel: (datum: ChartDataLabelDatum) => string,
  blankCellMode: ChartBlankCellMode,
): ChartLineSeriesReadModel[] {
  return series.map((item): ChartLineSeriesReadModel => {
    const valueAxis = getValueAxis(item);
    const categoryAxis = getCategoryAxis(item);
    const points = categories.map((categoryName, categoryIndex): ChartLinePointReadModel => {
      const value = getRenderableAxisValue(item.values[categoryIndex] ?? null, valueAxis);
      return {
        categoryIndex,
        categoryName,
        dataLabelText: value === null ? "" : formatDataLabel({
          categoryName,
          seriesName: item.name,
          value,
        }),
        value,
        valueLabel: value === null ? "" : formatLabel(value),
        xRatio: value === null
          ? valueAxis.baselineXRatio
          : normalizeAxisValue(value, valueAxis),
        yRatio: getCategoryBandCenterRatio(
          categoryIndex,
          categories.length,
          categoryAxis.reverse,
        ),
      };
    });
    return {
      axisGroup: item.axisGroup ?? "primary",
      baselineXRatio: valueAxis.baselineXRatio,
      baselineYRatio: valueAxis.baselineYRatio,
      color: item.color,
      index: item.index,
      name: item.name,
      points,
      segments: createLinePathSegments(points, blankCellMode),
      style: item.style,
    };
  });
}

function createLinePathSegments(
  points: readonly ChartLinePointReadModel[],
  blankCellMode: ChartBlankCellMode,
): string[] {
  const segments: string[] = [];
  let active: string[] = [];
  for (const point of points) {
    if (point.value === null) {
      if (blankCellMode === "connect") continue;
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

function createAreaSeries(
  lineSeries: readonly ChartLineSeriesReadModel[],
  blankCellMode: ChartBlankCellMode,
): ChartAreaSeriesReadModel[] {
  return lineSeries.map((series) => ({
    ...series,
    areas: createAreaPathSegments(series.points, series.baselineYRatio, blankCellMode),
  }));
}

function createAreaPathSegments(
  points: readonly ChartLinePointReadModel[],
  baselineYRatio: number,
  blankCellMode: ChartBlankCellMode,
): string[] {
  const areas: string[] = [];
  let active: ChartLinePointReadModel[] = [];
  const flush = () => {
    const first = active[0];
    const last = active[active.length - 1];
    if (!first || !last) return;
    areas.push([
      `M ${formatRatio(first.xRatio)} ${formatRatio(baselineYRatio)}`,
      ...active.map((point) => `L ${formatRatio(point.xRatio)} ${formatRatio(point.yRatio)}`),
      `L ${formatRatio(last.xRatio)} ${formatRatio(baselineYRatio)}`,
      "Z",
    ].join(" "));
    active = [];
  };

  for (const point of points) {
    if (point.value === null) {
      if (blankCellMode !== "connect") flush();
    } else {
      active.push(point);
    }
  }
  flush();
  return areas;
}

function createPieSlices(
  categories: readonly string[],
  categoryIndexes: readonly number[],
  series: readonly ChartSeriesReadModel[],
  innerRadius: number,
  outerRadius: number,
  categoryStyles: readonly (ChartSeriesStyle | undefined)[] | undefined,
  palette: readonly string[] | undefined,
  formatLabel: (value: number) => string,
  dataLabelPosition: ChartDataLabelOptionsReadModel["position"],
  formatDataLabel: (datum: ChartDataLabelDatum) => string,
): ChartPieSliceReadModel[] {
  const item = series[0];
  if (!item) return [];
  const values = categories.map((categoryName, visibleCategoryIndex) => ({
    categoryIndex: categoryIndexes[visibleCategoryIndex] ?? visibleCategoryIndex,
    categoryName,
    magnitude: Math.abs(item.values[visibleCategoryIndex] ?? 0),
    value: item.values[visibleCategoryIndex] ?? null,
  })).filter((entry): entry is typeof entry & { value: number } => (
    entry.value !== null && entry.magnitude > 0
  ));
  const total = values.reduce((sum, entry) => sum + entry.magnitude, 0);
  if (!(total > 0)) return [];

  let startRatio = 0;
  return values.map((entry, sliceIndex): ChartPieSliceReadModel => {
    const percentage = entry.magnitude / total;
    const endRatio = sliceIndex === values.length - 1 ? 1 : startRatio + percentage;
    const middleRatio = startRatio + percentage / 2;
    const canRenderOutsideLabel = outerRadius >= 1 - Number.EPSILON;
    const labelRadius = getCircularDataLabelRadius(
      innerRadius,
      outerRadius,
      dataLabelPosition,
      canRenderOutsideLabel,
    );
    const labelPoint = getCircularPoint(labelRadius, middleRatio);
    const labelXRatio = (labelPoint.x + CIRCULAR_DATA_LABEL_VIEWBOX_RADIUS)
      / (CIRCULAR_DATA_LABEL_VIEWBOX_RADIUS * 2);
    const labelYRatio = (labelPoint.y + CIRCULAR_DATA_LABEL_VIEWBOX_RADIUS)
      / (CIRCULAR_DATA_LABEL_VIEWBOX_RADIUS * 2);
    const outside = canRenderOutsideLabel
      && (dataLabelPosition === "outsideEnd" || dataLabelPosition === "callout");
    const labelAlign: ChartPieSliceReadModel["labelAlign"] = outside
      ? labelPoint.x < -0.08 ? "right" : labelPoint.x > 0.08 ? "left" : "center"
      : "center";
    const leaderLineStart = outside ? getCircularPoint(0.92, middleRatio) : null;
    const leaderLineEnd = outside ? getCircularPoint(1.08, middleRatio) : null;
    const slice = {
      categoryIndex: entry.categoryIndex,
      categoryName: entry.categoryName,
      color: getChartCategoryColor(categoryStyles, entry.categoryIndex, palette),
      endRatio,
      innerRadiusRatio: innerRadius,
      labelAlign,
      labelX: labelPoint.x,
      labelXRatio,
      labelY: labelPoint.y,
      labelYRatio,
      ...(leaderLineStart && leaderLineEnd ? {
        leaderLine: [
          `M ${formatRatio(leaderLineStart.x)} ${formatRatio(leaderLineStart.y)}`,
          `L ${formatRatio(leaderLineEnd.x)} ${formatRatio(leaderLineEnd.y)}`,
        ].join(" "),
      } : {}),
      outerRadiusRatio: outerRadius,
      path: createCircularSlicePath(startRatio, endRatio, innerRadius, outerRadius),
      percentage,
      percentageLabel: `${Number((percentage * 100).toFixed(1))}%`,
      seriesIndex: item.index,
      seriesName: item.name,
      startRatio,
      value: entry.value,
      dataLabelText: formatDataLabel({
        categoryName: entry.categoryName,
        percentage,
        seriesName: item.name,
        value: entry.value,
      }),
      valueLabel: formatLabel(entry.value),
    };
    startRatio = endRatio;
    return slice;
  });
}

/**
 * XLSX Doughnut series are concentric rings. The first series owns the
 * innermost ring and the last series reaches the chart's outer radius. The
 * single-series case retains the original 0.58-to-1 geometry exactly.
 */
function createDoughnutSlices(
  categories: readonly string[],
  categoryIndexes: readonly number[],
  series: readonly ChartSeriesReadModel[],
  categoryStyles: readonly (ChartSeriesStyle | undefined)[] | undefined,
  palette: readonly string[] | undefined,
  formatLabel: (value: number) => string,
  dataLabelPosition: ChartDataLabelOptionsReadModel["position"],
  formatDataLabel: (datum: ChartDataLabelDatum) => string,
): ChartPieSliceReadModel[] {
  if (series.length === 0) return [];
  const ringWidth = (1 - DOUGHNUT_INNER_RADIUS_RATIO) / series.length;
  return series.flatMap((item, ringIndex) => {
    const innerRadius = Number((
      DOUGHNUT_INNER_RADIUS_RATIO + ringIndex * ringWidth
    ).toFixed(4));
    const outerRadius = ringIndex === series.length - 1
      ? 1
      : Number((
          DOUGHNUT_INNER_RADIUS_RATIO + (ringIndex + 1) * ringWidth
        ).toFixed(4));
    return createPieSlices(
      categories,
      categoryIndexes,
      [item],
      innerRadius,
      outerRadius,
      categoryStyles,
      palette,
      formatLabel,
      dataLabelPosition,
      formatDataLabel,
    );
  });
}

function createCircularSlicePath(
  startRatio: number,
  endRatio: number,
  innerRadius: number,
  outerRadius = 1,
): string {
  const span = endRatio - startRatio;
  const innerArcRadius = formatRatio(innerRadius);
  const outerArcRadius = formatRatio(outerRadius);
  const outerStart = getCircularPoint(outerRadius, startRatio);
  const outerEnd = getCircularPoint(outerRadius, endRatio);
  if (span >= 1 - Number.EPSILON) {
    const outerMiddle = getCircularPoint(outerRadius, startRatio + 0.5);
    if (innerRadius <= 0) {
      return [
        "M 0 0",
        `L ${formatRatio(outerStart.x)} ${formatRatio(outerStart.y)}`,
        `A ${outerArcRadius} ${outerArcRadius} 0 1 1 ${formatRatio(outerMiddle.x)} ${formatRatio(outerMiddle.y)}`,
        `A ${outerArcRadius} ${outerArcRadius} 0 1 1 ${formatRatio(outerStart.x)} ${formatRatio(outerStart.y)}`,
        "Z",
      ].join(" ");
    }
    const innerStart = getCircularPoint(innerRadius, startRatio);
    const innerMiddle = getCircularPoint(innerRadius, startRatio + 0.5);
    return [
      `M ${formatRatio(outerStart.x)} ${formatRatio(outerStart.y)}`,
      `A ${outerArcRadius} ${outerArcRadius} 0 1 1 ${formatRatio(outerMiddle.x)} ${formatRatio(outerMiddle.y)}`,
      `A ${outerArcRadius} ${outerArcRadius} 0 1 1 ${formatRatio(outerStart.x)} ${formatRatio(outerStart.y)}`,
      `L ${formatRatio(innerStart.x)} ${formatRatio(innerStart.y)}`,
      `A ${innerArcRadius} ${innerArcRadius} 0 1 0 ${formatRatio(innerMiddle.x)} ${formatRatio(innerMiddle.y)}`,
      `A ${innerArcRadius} ${innerArcRadius} 0 1 0 ${formatRatio(innerStart.x)} ${formatRatio(innerStart.y)}`,
      "Z",
    ].join(" ");
  }

  const largeArc = span > 0.5 ? 1 : 0;
  if (innerRadius <= 0) {
    return [
      "M 0 0",
      `L ${formatRatio(outerStart.x)} ${formatRatio(outerStart.y)}`,
      `A ${outerArcRadius} ${outerArcRadius} 0 ${largeArc} 1 ${formatRatio(outerEnd.x)} ${formatRatio(outerEnd.y)}`,
      "Z",
    ].join(" ");
  }
  const innerEnd = getCircularPoint(innerRadius, endRatio);
  const innerStart = getCircularPoint(innerRadius, startRatio);
  return [
    `M ${formatRatio(outerStart.x)} ${formatRatio(outerStart.y)}`,
    `A ${outerArcRadius} ${outerArcRadius} 0 ${largeArc} 1 ${formatRatio(outerEnd.x)} ${formatRatio(outerEnd.y)}`,
    `L ${formatRatio(innerEnd.x)} ${formatRatio(innerEnd.y)}`,
    `A ${innerArcRadius} ${innerArcRadius} 0 ${largeArc} 0 ${formatRatio(innerStart.x)} ${formatRatio(innerStart.y)}`,
    "Z",
  ].join(" ");
}

function getCircularDataLabelRadius(
  innerRadius: number,
  outerRadius: number,
  position: ChartDataLabelOptionsReadModel["position"],
  canRenderOutsideLabel: boolean,
): number {
  if (outerRadius < 1 - Number.EPSILON) {
    switch (position) {
      case "insideBase":
        return innerRadius + (outerRadius - innerRadius) * 0.25;
      case "insideEnd":
        return outerRadius - (outerRadius - innerRadius) * 0.25;
      case "outsideEnd":
      case "callout":
      case "center":
      case "auto":
      case "bestFit":
      default:
        return (innerRadius + outerRadius) / 2;
    }
  }
  switch (position) {
    case "outsideEnd":
      return canRenderOutsideLabel ? 1.04 : (innerRadius + outerRadius) / 2;
    case "callout":
      return canRenderOutsideLabel ? 0.98 : (innerRadius + outerRadius) / 2;
    case "center":
      return innerRadius > 0 ? (1 + innerRadius) / 2 : 0.56;
    case "insideBase":
      return innerRadius > 0 ? innerRadius + 0.1 : 0.28;
    case "insideEnd":
      return 0.82;
    case "auto":
    case "bestFit":
    default:
      return innerRadius > 0 ? (1 + innerRadius) / 2 : 0.64;
  }
}

function getCircularPoint(radius: number, ratio: number): { x: number; y: number } {
  const angle = ratio * Math.PI * 2 - Math.PI / 2;
  return {
    x: Math.cos(angle) * radius,
    y: Math.sin(angle) * radius,
  };
}

function createScatterSeries(
  categories: readonly string[],
  categoryIndexes: readonly number[],
  series: readonly ChartSeriesReadModel[],
  valueAxis: ChartValueAxisReadModel,
  formatLabel: (value: number) => string,
  xAxisSpec?: ChartAxisSpec,
  formatXAxisLabel: (value: number) => string = formatAxisTickLabel,
  formatDataLabel: (datum: ChartDataLabelDatum) => string = ({ value }) => formatLabel(value),
  blankCellMode: ChartBlankCellMode = "gap",
): { series: ChartScatterSeriesReadModel[]; xAxis: ChartValueAxisReadModel } {
  const parsedCategories = categories.map((category) => parseFiniteNumber(category));
  const useCategoryValues = parsedCategories.every((value) => value !== null);
  const visibleCategoryIndexByPointIndex = new Map(
    categories.map((_, visibleIndex) => (
      [categoryIndexes[visibleIndex] ?? visibleIndex, visibleIndex] as const
    )),
  );
  const getCategoryName = (pointIndex: number): string => {
    const visibleIndex = visibleCategoryIndexByPointIndex.get(pointIndex);
    return visibleIndex === undefined
      ? `${pointIndex + 1}`
      : categories[visibleIndex] ?? `${pointIndex + 1}`;
  };
  const getFallbackXValue = (pointIndex: number): number => {
    const visibleIndex = visibleCategoryIndexByPointIndex.get(pointIndex);
    return useCategoryValues && visibleIndex !== undefined
      ? parsedCategories[visibleIndex] ?? pointIndex + 1
      : pointIndex + 1;
  };
  const fallbackXValues = categories.map((_, visibleIndex) => (
    getFallbackXValue(categoryIndexes[visibleIndex] ?? visibleIndex)
  ));
  const xValues = series.flatMap((item) => (
    item.xValues
      ? item.xValues.filter((value): value is number => value !== null)
      : item.pointIndexes
        ? item.pointIndexes.map((pointIndex) => getFallbackXValue(pointIndex))
        : fallbackXValues
  ));
  const xAxis = createNumericAxis(xValues, formatXAxisLabel, xAxisSpec);
  return {
    series: series.map((item) => {
      const hasExplicitXValues = item.xValues !== undefined;
      const dataIndexByPointIndex = item.pointIndexes
        ? new Map(item.pointIndexes.map((pointIndex, dataIndex) => (
            [pointIndex, dataIndex] as const
          )))
        : null;
      const lastPointIndex = item.pointIndexes && item.pointIndexes.length > 0
        ? Math.max(...item.pointIndexes)
        : -1;
      const lastCategoryIndex = categoryIndexes.length > 0
        ? Math.max(...categoryIndexes)
        : categories.length - 1;
      const pointCount = Math.max(
        lastCategoryIndex + 1,
        dataIndexByPointIndex ? lastPointIndex + 1 : item.values.length,
        dataIndexByPointIndex ? 0 : item.xValues?.length ?? 0,
      );
      const points = Array.from({ length: pointCount }, (_, categoryIndex): ChartScatterPointReadModel => {
        const categoryName = getCategoryName(categoryIndex);
        const dataIndex = dataIndexByPointIndex
          ? dataIndexByPointIndex.get(categoryIndex)
          : categoryIndex;
        const xValue = dataIndex === undefined
          ? null
          : hasExplicitXValues
            ? item.xValues?.[dataIndex] ?? null
            : getFallbackXValue(categoryIndex);
        const xValueIsRenderable = xValue !== null
          && isAxisValueRenderable(xValue, xAxis);
        const value = xValueIsRenderable
          ? getRenderableAxisValue(
              dataIndex === undefined ? null : item.values[dataIndex] ?? null,
              valueAxis,
            )
          : null;
        return {
          categoryIndex,
          categoryName,
          dataLabelText: value === null ? "" : formatDataLabel({
            categoryName,
            seriesName: item.name,
            value,
          }),
          value,
          valueLabel: value === null ? "" : formatLabel(value),
          xLabel: xValue === null
            ? ""
            : hasExplicitXValues
              ? formatXAxisLabel(xValue)
              : useCategoryValues
                ? categoryName
                : String(categoryIndex + 1),
          xRatio: xValue !== null && xValueIsRenderable
            ? normalizeAxisValue(xValue, xAxis)
            : xAxis.baselineXRatio,
          xValue,
          yRatio: value === null
            ? valueAxis.baselineYRatio
            : 1 - normalizeAxisValue(value, valueAxis),
        };
      });
      return {
        axisGroup: item.axisGroup ?? "primary",
        color: item.color,
        index: item.index,
        name: item.name,
        points,
        segments: createLinePathSegments(points, blankCellMode),
        style: item.style,
      };
    }),
    xAxis,
  };
}

function filterBubbleAxisSeries(
  series: readonly ChartSeriesReadModel[],
  categoryCount: number,
  xAxis: ChartAxisSpec | undefined,
  yAxis: ChartAxisSpec | undefined,
): ChartSeriesReadModel[] {
  return series.map((item) => ({
    ...item,
    values: item.values.map((value, index) => {
      if (index >= categoryCount) return null;
      const xValue = item.xValues?.[index];
      const size = item.bubbleSizes?.[index];
      if (value === null || xValue === null || xValue === undefined || size === null || size === undefined || size <= 0) {
        return null;
      }
      if ((xAxis?.logarithmic && xValue <= 0) || (yAxis?.logarithmic && value <= 0)) {
        return null;
      }
      return value;
    }),
  }));
}

function filterScatterValueAxisSeries(
  series: readonly ChartSeriesReadModel[],
  chartType: ChartType,
  xAxis: ChartAxisSpec | undefined,
): ChartSeriesReadModel[] {
  return series.map((item) => {
    if (
      getComboSeriesType(chartType, item) !== "scatter"
      || item.xValues === undefined
    ) {
      return item;
    }
    return {
      ...item,
      values: item.values.map((value, index) => {
        const xValue = item.xValues?.[index];
        if (xValue === null || xValue === undefined) return null;
        if (xAxis?.logarithmic && xValue <= 0) return null;
        return value;
      }),
    };
  });
}

function createBubbleSeries(
  categories: readonly string[],
  categoryIndexes: readonly number[],
  series: readonly ChartSeriesReadModel[],
  valueAxis: ChartValueAxisReadModel,
  formatLabel: (value: number) => string,
  xAxisSpec?: ChartAxisSpec,
  formatXAxisLabel: (value: number) => string = formatAxisTickLabel,
  formatDataLabel: (datum: ChartDataLabelDatum) => string = ({ value }) => formatLabel(value),
): { series: ChartBubbleSeriesReadModel[]; xAxis: ChartValueAxisReadModel } {
  const xValues = series.flatMap((item) => item.values.flatMap((value, index) => {
    if (index >= categories.length) return [];
    const xValue = item.xValues?.[index];
    const size = item.bubbleSizes?.[index];
    return value !== null
      && xValue !== null
      && xValue !== undefined
      && size !== null
      && size !== undefined
      && size > 0
      ? [xValue]
      : [];
  }));
  const xAxis = createNumericAxis(xValues, formatXAxisLabel, xAxisSpec);
  const renderableSizes = series.flatMap((item) => item.values.flatMap((value, index) => {
    if (index >= categories.length) return [];
    const xValue = item.xValues?.[index];
    const size = item.bubbleSizes?.[index];
    return value !== null
      && xValue !== null
      && xValue !== undefined
      && size !== null
      && size !== undefined
      && size > 0
      && isAxisValueRenderable(xValue, xAxis)
      && isAxisValueRenderable(value, valueAxis)
      ? [size]
      : [];
  }));
  const maxSize = renderableSizes.length > 0 ? Math.max(...renderableSizes) : 1;
  return {
    series: series.map((item): ChartBubbleSeriesReadModel => {
      const dataIndexByPointIndex = item.pointIndexes
        ? new Map(item.pointIndexes.map((pointIndex, dataIndex) => (
            [pointIndex, dataIndex] as const
          )))
        : null;
      return {
        axisGroup: "primary",
        color: item.color,
        index: item.index,
        name: item.name,
        points: categories.flatMap((categoryName, visibleCategoryIndex): ChartBubblePointReadModel[] => {
          const categoryIndex = categoryIndexes[visibleCategoryIndex]
            ?? visibleCategoryIndex;
          const dataIndex = dataIndexByPointIndex?.get(categoryIndex)
            ?? (dataIndexByPointIndex ? -1 : visibleCategoryIndex);
          const xValue = dataIndex >= 0 ? item.xValues?.[dataIndex] : undefined;
          const value = dataIndex >= 0 ? item.values[dataIndex] : undefined;
          const bubbleSize = dataIndex >= 0 ? item.bubbleSizes?.[dataIndex] : undefined;
          if (
            xValue === null
            || xValue === undefined
            || value === null
            || value === undefined
            || bubbleSize === null
            || bubbleSize === undefined
            || bubbleSize <= 0
            || !isAxisValueRenderable(xValue, xAxis)
            || !isAxisValueRenderable(value, valueAxis)
          ) return [];
          return [{
            bubbleSize,
            bubbleSizeLabel: formatLabel(bubbleSize),
            categoryIndex,
            categoryName,
            dataLabelText: formatDataLabel({
              categoryName,
              seriesName: item.name,
              value,
            }),
            radiusRatio: Number(Math.sqrt(bubbleSize / maxSize).toFixed(4)),
            value,
            valueLabel: formatLabel(value),
            xLabel: formatXAxisLabel(xValue),
            xRatio: normalizeAxisValue(xValue, xAxis),
            xValue,
            yRatio: 1 - normalizeAxisValue(value, valueAxis),
          }];
        }),
        style: item.style,
      };
    }),
    xAxis,
  };
}

function parseFiniteNumber(value: string): number | null {
  const normalized = value.trim();
  if (!normalized) return null;
  const parsed = Number(normalized);
  return Number.isFinite(parsed) ? parsed : null;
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

function createLinearAxisTicks(
  min: number,
  max: number,
  step: number,
  span: number,
  crossingValue: number,
  formatLabel: (value: number) => string,
): ChartValueAxisTickReadModel[] {
  const count = Math.max(1, Math.round((max - min) / step));
  return Array.from({ length: count + 1 }, (_, index) => (
    normalizeTickValue(min + index * step)
  )).map((value): ChartValueAxisTickReadModel => {
    const ratio = normalizeLinearAxisValue(value, min, span);
    return {
      isBaseline: axisValuesEqual(value, crossingValue),
      label: formatLabel(value),
      ratio,
      value,
      xRatio: ratio,
      yRatio: 1 - ratio,
    };
  });
}

function createLogarithmicAxisTicks(
  min: number,
  max: number,
  logBase: number,
  crossingValue: number,
  formatLabel: (value: number) => string,
): ChartValueAxisTickReadModel[] {
  const firstExponent = Math.ceil(logarithm(min, logBase) - Number.EPSILON);
  const lastExponent = Math.floor(logarithm(max, logBase) + Number.EPSILON);
  const exponentCount = Math.min(100, Math.max(0, lastExponent - firstExponent + 1));
  const values = exponentCount > 0
    ? Array.from({ length: exponentCount }, (_, index) => (
        normalizeLogTickValue(Math.pow(logBase, firstExponent + index))
      ))
    : [min, max];
  return values.map((value): ChartValueAxisTickReadModel => {
    const ratio = normalizeLogarithmicAxisValue(value, min, max, logBase);
    return {
      isBaseline: axisValuesEqual(value, crossingValue),
      label: formatLabel(value),
      ratio,
      value,
      xRatio: ratio,
      yRatio: 1 - ratio,
    };
  });
}

function normalizeAxisValue(value: number, axis: ChartValueAxisReadModel): number {
  return axis.scale === "logarithmic"
    ? normalizeLogarithmicAxisValue(value, axis.min, axis.max, axis.logBase)
    : normalizeLinearAxisValue(value, axis.min, axis.span);
}

function normalizeLinearAxisValue(value: number, min: number, span: number): number {
  return clampRatio((value - min) / span);
}

function normalizeLogarithmicAxisValue(
  value: number,
  min: number,
  max: number,
  logBase: number,
): number {
  if (!(value > 0) || !(min > 0) || !(max > min)) return 0;
  const transformedMin = logarithm(min, logBase);
  const transformedSpan = logarithm(max, logBase) - transformedMin;
  return clampRatio((logarithm(value, logBase) - transformedMin) / transformedSpan);
}

function logarithm(value: number, base: number): number {
  return Math.log(value) / Math.log(base);
}

function axisValuesEqual(left: number, right: number): boolean {
  const scale = Math.max(1, Math.abs(left), Math.abs(right));
  return Math.abs(left - right) <= Number.EPSILON * scale * 8;
}

function normalizeLogTickValue(value: number): number {
  const normalized = Number(value.toPrecision(12));
  return Object.is(normalized, -0) ? 0 : normalized;
}

function clampRatio(value: number): number {
  if (!Number.isFinite(value)) return 0;
  return Math.min(1, Math.max(0, value));
}

function clampValue(value: number, min: number, max: number): number {
  return Math.min(max, Math.max(min, value));
}

function isAxisValueRenderable(value: number, axis: ChartValueAxisReadModel): boolean {
  return Number.isFinite(value) && (axis.scale === "linear" || value > 0);
}

function getRenderableAxisValue(
  value: number | null,
  axis: ChartValueAxisReadModel,
): number | null {
  return value !== null && isAxisValueRenderable(value, axis) ? value : null;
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

function normalizeChartValue(
  value: number | null,
  blankCellMode: ChartBlankCellMode,
): number | null {
  if (typeof value === "number" && Number.isFinite(value)) return value;
  return blankCellMode === "zero" ? 0 : null;
}
