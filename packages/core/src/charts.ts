import { normalizeBounds } from "./bounds";
import type {
  ChartDataSource,
  ChartCellReference,
  ChartRangeReference,
  ChartSeriesSpec,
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

export function normalizeChartRangeReference(
  reference: ChartRangeReference | undefined,
): ChartRangeReference | undefined {
  if (!reference?.sheetId) return undefined;
  const bounds = normalizeBounds(reference.range);
  if (bounds.topLeft.row < 0 || bounds.topLeft.col < 0) return undefined;
  if (
    bounds.bottomRight.row > bounds.topLeft.row
    && bounds.bottomRight.col > bounds.topLeft.col
  ) {
    return undefined;
  }
  return {
    range: {
      start: { ...bounds.topLeft },
      end: { ...bounds.bottomRight },
    },
    sheetId: reference.sheetId,
  };
}

export function normalizeChartSeriesSpec(
  series: ChartSeriesSpec | undefined,
): ChartSeriesSpec | undefined {
  if (!series) return undefined;
  const sourceIndex = series.sourceIndex !== undefined
    && Number.isInteger(series.sourceIndex)
    && series.sourceIndex >= 0
    ? series.sourceIndex
    : undefined;
  const valuesSource = normalizeChartRangeReference(series.valuesSource);
  if ((sourceIndex === undefined) === (valuesSource === undefined)) return undefined;
  const color = normalizeDocumentColor(series.color);
  const name = series.name?.trim();
  const nameSource = normalizeChartCellReference(series.nameSource);
  return {
    ...(color ? { color } : {}),
    ...(nameSource ? { nameSource } : name ? { name } : {}),
    ...(sourceIndex === undefined ? {} : { sourceIndex }),
    ...(valuesSource ? { valuesSource } : {}),
  };
}

export function normalizeChartCellReference(
  reference: ChartCellReference | undefined,
): ChartCellReference | undefined {
  if (
    !reference?.sheetId
    || !Number.isInteger(reference.cell.row)
    || !Number.isInteger(reference.cell.col)
    || reference.cell.row < 0
    || reference.cell.col < 0
  ) {
    return undefined;
  }
  return {
    cell: { ...reference.cell },
    sheetId: reference.sheetId,
  };
}

export function normalizeChartSeries(
  series: readonly ChartSeriesSpec[] | undefined,
): ChartSeriesSpec[] | undefined {
  if (!series) return undefined;
  const sourceIndexes = new Set<number>();
  const normalized: ChartSeriesSpec[] = [];
  for (const candidate of series) {
    const item = normalizeChartSeriesSpec(candidate);
    if (!item) continue;
    if (item.sourceIndex !== undefined) {
      if (sourceIndexes.has(item.sourceIndex)) continue;
      sourceIndexes.add(item.sourceIndex);
    }
    normalized.push(item);
  }
  return normalized;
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
    categorySource: normalizeChartRangeReference(spec.categorySource),
    categoryStyles: normalizeChartSeriesStyles(spec.categoryStyles),
    series: normalizeChartSeries(spec.series),
    seriesStyles: normalizeChartSeriesStyles(spec.seriesStyles),
    type: normalizeChartType(spec.type),
    source: cloneChartDataSource(spec.source),
  };
}

export function normalizeChartSpec(
  spec: ChartSheetObjectSpec | undefined,
): ChartSheetObjectSpec {
  return {
    categorySource: normalizeChartRangeReference(spec?.categorySource),
    categoryStyles: normalizeChartSeriesStyles(spec?.categoryStyles),
    dataLabels: spec?.dataLabels ?? false,
    showCategoryAxis: spec?.showCategoryAxis ?? true,
    showGridlines: spec?.showGridlines ?? true,
    showLegend: spec?.showLegend ?? true,
    showValueAxis: spec?.showValueAxis ?? true,
    series: normalizeChartSeries(spec?.series),
    seriesStyles: normalizeChartSeriesStyles(spec?.seriesStyles),
    ...(spec?.title?.trim() ? { title: spec.title.trim() } : {}),
    type: normalizeChartType(spec?.type),
    source: normalizeChartDataSource(spec?.source),
  };
}
