import { normalizeBounds } from "./bounds";
import type {
  ChartDataSource,
  ChartSeriesStyle,
  ChartSheetObjectSpec,
  ChartSourceOrientation,
  ChartType,
} from "./types";
import { normalizeDocumentColor } from "./document-colors";

const DEFAULT_CHART_TYPE: ChartType = "column";
const DEFAULT_CHART_SOURCE_ORIENTATION: ChartSourceOrientation = "columns";

const CHART_TYPES = new Set<ChartType>([
  "column",
  "bar",
  "line",
  "area",
  "pie",
  "doughnut",
  "scatter",
]);

export function normalizeChartType(type: ChartType | undefined): ChartType {
  return type && CHART_TYPES.has(type) ? type : DEFAULT_CHART_TYPE;
}

export function normalizeChartSourceOrientation(
  orientation: ChartSourceOrientation | undefined,
): ChartSourceOrientation {
  return orientation === "rows" ? "rows" : DEFAULT_CHART_SOURCE_ORIENTATION;
}

export function cloneChartDataSource(
  source: ChartDataSource | undefined,
): ChartDataSource | undefined {
  if (!source) return undefined;
  switch (source.kind) {
    case "range":
      return {
        kind: "range",
        sheetId: source.sheetId,
        range: {
          start: { ...source.range.start },
          end: { ...source.range.end },
        },
        orientation: normalizeChartSourceOrientation(source.orientation),
      };
  }
}

export function normalizeChartDataSource(
  source: ChartDataSource | undefined,
): ChartDataSource | undefined {
  if (!source) return undefined;
  switch (source.kind) {
    case "range": {
      if (!source.sheetId) return undefined;
      const bounds = normalizeBounds(source.range);
      if (
        bounds.topLeft.row < 0
        || bounds.topLeft.col < 0
        || bounds.bottomRight.row < bounds.topLeft.row
        || bounds.bottomRight.col < bounds.topLeft.col
      ) {
        return undefined;
      }

      return {
        kind: "range",
        sheetId: source.sheetId,
        range: {
          start: { ...bounds.topLeft },
          end: { ...bounds.bottomRight },
        },
        orientation: normalizeChartSourceOrientation(source.orientation),
      };
    }
  }
}

export function normalizeChartSeriesStyle(
  style: ChartSeriesStyle | undefined,
): ChartSeriesStyle | undefined {
  const color = normalizeDocumentColor(style?.color);
  return color ? { color } : undefined;
}

export function normalizeChartSeriesStyles(
  styles: readonly ChartSeriesStyle[] | undefined,
): ChartSeriesStyle[] | undefined {
  if (!styles) return undefined;

  const normalized = Array.from(styles, normalizeChartSeriesStyle);
  while (normalized.length > 0 && !normalized[normalized.length - 1]) {
    normalized.pop();
  }

  return normalized.length > 0
    ? normalized.map((style) => style ? { ...style } : {})
    : undefined;
}

export function cloneChartSpec(
  spec: ChartSheetObjectSpec | undefined,
): ChartSheetObjectSpec | undefined {
  if (!spec) return undefined;
  return {
    ...spec,
    seriesStyles: normalizeChartSeriesStyles(spec.seriesStyles),
    type: normalizeChartType(spec.type),
    source: cloneChartDataSource(spec.source),
  };
}

export function normalizeChartSpec(
  spec: ChartSheetObjectSpec | undefined,
): ChartSheetObjectSpec {
  return {
    dataLabels: spec?.dataLabels ?? false,
    showCategoryAxis: spec?.showCategoryAxis ?? true,
    showGridlines: spec?.showGridlines ?? true,
    showLegend: spec?.showLegend ?? true,
    showValueAxis: spec?.showValueAxis ?? true,
    seriesStyles: normalizeChartSeriesStyles(spec?.seriesStyles),
    ...(spec?.title?.trim() ? { title: spec.title.trim() } : {}),
    type: normalizeChartType(spec?.type),
    source: normalizeChartDataSource(spec?.source),
  };
}
