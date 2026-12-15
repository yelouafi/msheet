import { normalizeBounds } from "./bounds";
import { normalizeDocumentColor } from "./document-colors";
import type {
  ChartAreaStyle,
  ChartAxesSpec,
  ChartAxisGroup,
  ChartAxisSpec,
  ChartBlankCellMode,
  ChartCellReference,
  ChartDataLabelsSpec,
  ChartDataOptions,
  ChartDataSource,
  ChartFillStyle,
  ChartGridlineStyle,
  ChartLegendSpec,
  ChartLineDashStyle,
  ChartLineStyle,
  ChartMarkerShape,
  ChartMarkerStyle,
  ChartRangeReference,
  ChartCategoryStyle,
  ChartSeriesSpec,
  ChartSeriesStyle,
  ChartSheetObjectSpec,
  ChartSourceOrientation,
  ChartStyleSpec,
  ChartTextSpec,
  ChartTextStyle,
  ChartTitleOptions,
  ChartType,
} from "./types";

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
  "bubble",
]);
const AXIS_GROUPS = new Set<ChartAxisGroup>(["primary", "secondary"]);
const BLANK_CELL_MODES = new Set<ChartBlankCellMode>(["gap", "zero", "connect"]);
const LINE_DASH_STYLES = new Set<ChartLineDashStyle>([
  "solid",
  "dash",
  "dot",
  "dashDot",
  "longDash",
]);
const MARKER_SHAPES = new Set<ChartMarkerShape>([
  "automatic",
  "circle",
  "dash",
  "diamond",
  "dot",
  "none",
  "plus",
  "square",
  "star",
  "triangle",
  "x",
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
  return normalizeChartDataSource(source);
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
    case "table": {
      const tableId = source.tableId?.trim();
      if (!tableId) return undefined;
      const columnIds = normalizeStringList(source.columnIds);
      return {
        kind: "table",
        tableId,
        ...(columnIds ? { columnIds } : {}),
        ...(source.includeTotals ? { includeTotals: true } : {}),
        orientation: normalizeChartSourceOrientation(source.orientation),
      };
    }
    case "namedRange": {
      const name = source.name?.trim();
      if (!name) return undefined;
      const scope = source.scope;
      if (scope && scope.kind !== "workbook" && (scope.kind !== "worksheet" || !scope.sheetId)) return undefined;
      return {
        kind: "namedRange",
        name,
        ...(scope ? {scope: scope.kind === "workbook" ? {kind: "workbook" as const} : {kind: "worksheet" as const, sheetId: scope.sheetId}} : {}),
        orientation: normalizeChartSourceOrientation(source.orientation),
      };
    }
    case "pivotTableResult": {
      const pivotTableId = source.pivotTableId?.trim();
      if (!pivotTableId) return undefined;
      return {
        kind: "pivotTableResult",
        pivotTableId,
        orientation: normalizeChartSourceOrientation(source.orientation),
      };
    }
  }
}

export function normalizeChartDataOptions(
  options: ChartDataOptions | undefined,
): ChartDataOptions | undefined {
  if (!options) return undefined;
  const blankCellMode = options.blankCellMode && BLANK_CELL_MODES.has(options.blankCellMode)
    ? options.blankCellMode
    : undefined;
  const normalized = {
    ...(blankCellMode ? { blankCellMode } : {}),
    ...normalizeOptionalBoolean("includeFilteredRows", options.includeFilteredRows),
    ...normalizeOptionalBoolean("includeHiddenColumns", options.includeHiddenColumns),
    ...normalizeOptionalBoolean("includeHiddenRows", options.includeHiddenRows),
  };
  return hasKeys(normalized) ? normalized : undefined;
}

export function normalizeChartFillStyle(
  style: ChartFillStyle | undefined,
): ChartFillStyle | undefined {
  if (!style) return undefined;
  const color = normalizeDocumentColor(style.color);
  const transparency = normalizeRatio(style.transparency);
  const normalized = {
    ...(color ? { color } : {}),
    ...(transparency !== undefined ? { transparency } : {}),
  };
  return hasKeys(normalized) ? normalized : undefined;
}

export function normalizeChartLineStyle(
  style: ChartLineStyle | undefined,
): ChartLineStyle | undefined {
  if (!style) return undefined;
  const color = normalizeDocumentColor(style.color);
  const dash = style.dash && LINE_DASH_STYLES.has(style.dash) ? style.dash : undefined;
  const transparency = normalizeRatio(style.transparency);
  const width = normalizePositiveNumber(style.width);
  const normalized = {
    ...(color ? { color } : {}),
    ...(dash ? { dash } : {}),
    ...(transparency !== undefined ? { transparency } : {}),
    ...(width !== undefined ? { width } : {}),
  };
  return hasKeys(normalized) ? normalized : undefined;
}

export function normalizeChartMarkerStyle(
  style: ChartMarkerStyle | undefined,
): ChartMarkerStyle | undefined {
  if (!style) return undefined;
  const fill = normalizeChartFillStyle(style.fill);
  const line = normalizeChartLineStyle(style.line);
  const shape = style.shape && MARKER_SHAPES.has(style.shape) ? style.shape : undefined;
  const size = normalizePositiveNumber(style.size);
  const normalized = {
    ...(fill ? { fill } : {}),
    ...(line ? { line } : {}),
    ...(shape ? { shape } : {}),
    ...(size !== undefined ? { size } : {}),
  };
  return hasKeys(normalized) ? normalized : undefined;
}

export function normalizeChartSeriesStyle(
  style: ChartSeriesStyle | undefined,
): ChartSeriesStyle | undefined {
  if (!style) return undefined;
  const color = normalizeDocumentColor(style.color);
  const fill = normalizeChartFillStyle(style.fill);
  const line = normalizeChartLineStyle(style.line);
  const marker = normalizeChartMarkerStyle(style.marker);
  const normalized = {
    ...(color ? { color } : {}),
    ...(fill ? { fill } : {}),
    ...(line ? { line } : {}),
    ...(marker ? { marker } : {}),
  };
  return hasKeys(normalized) ? normalized : undefined;
}

export function normalizeChartTextStyle(
  style: ChartTextStyle | undefined,
): ChartTextStyle | undefined {
  if (!style) return undefined;
  const color = normalizeDocumentColor(style.color);
  const fontFamily = normalizeOptionalText(style.fontFamily);
  const fontSize = normalizePositiveNumber(style.fontSize);
  const normalized = {
    ...normalizeOptionalBoolean("bold", style.bold),
    ...(color ? { color } : {}),
    ...(fontFamily ? { fontFamily } : {}),
    ...(fontSize !== undefined ? { fontSize } : {}),
    ...normalizeOptionalBoolean("italic", style.italic),
  };
  return hasKeys(normalized) ? normalized : undefined;
}

export function normalizeChartTextSpec(
  spec: ChartTextSpec | undefined,
): ChartTextSpec | undefined {
  if (!spec) return undefined;
  const source = normalizeChartCellReference(spec.source);
  const style = normalizeChartTextStyle(spec.style);
  const text = normalizeOptionalText(spec.text);
  const normalized = {
    ...(source ? { source } : {}),
    ...(style ? { style } : {}),
    ...(text ? { text } : {}),
  };
  return hasKeys(normalized) ? normalized : undefined;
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
  ownerChartType?: ChartType,
): ChartSeriesSpec | undefined {
  if (!series) return undefined;
  const sourceIndex = series.sourceIndex !== undefined
    && Number.isInteger(series.sourceIndex)
    && series.sourceIndex >= 0
    ? series.sourceIndex
    : undefined;
  const sourceLine = normalizeChartRangeReference(series.sourceLine);
  const valuesSource = normalizeChartRangeReference(series.valuesSource);
  const bubbleSizeSource = normalizeChartRangeReference(series.bubbleSizeSource);
  const xValuesSource = normalizeChartRangeReference(series.xValuesSource);
  if (ownerChartType === "bubble") {
    if (
      sourceIndex === undefined
      && !valuesSource
      && !xValuesSource
      && !bubbleSizeSource
    ) {
      return undefined;
    }
  } else if ((sourceIndex === undefined && !sourceLine) === (valuesSource === undefined)) {
    return undefined;
  }
  const axisGroup = series.axisGroup && AXIS_GROUPS.has(series.axisGroup)
    ? series.axisGroup
    : undefined;
  const chartType = series.chartType && CHART_TYPES.has(series.chartType)
    ? series.chartType
    : undefined;
  const color = normalizeDocumentColor(series.color);
  const name = normalizeOptionalText(series.name);
  const nameSource = normalizeChartCellReference(series.nameSource);
  const semanticKey = normalizeOptionalText(series.semanticKey);
  const style = normalizeChartSeriesStyle(series.style);
  return {
    ...(axisGroup ? { axisGroup } : {}),
    ...(bubbleSizeSource ? { bubbleSizeSource } : {}),
    ...(chartType ? { chartType } : {}),
    ...(color ? { color } : {}),
    ...(ownerChartType === "bubble"
      ? {
          ...(name ? { name } : {}),
          ...(nameSource ? { nameSource } : {}),
        }
      : nameSource ? { nameSource } : name ? { name } : {}),
    ...(semanticKey ? { semanticKey } : {}),
    ...(sourceIndex === undefined ? {} : { sourceIndex }),
    ...(sourceLine ? {sourceLine} : {}),
    ...(style ? { style } : {}),
    ...(valuesSource ? { valuesSource } : {}),
    ...(xValuesSource ? { xValuesSource } : {}),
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
  chartType?: ChartType,
): ChartSeriesSpec[] | undefined {
  if (!series) return undefined;
  const sourceIndexes = new Set<number>();
  const normalized: ChartSeriesSpec[] = [];
  for (const candidate of series) {
    const item = normalizeChartSeriesSpec(candidate, chartType);
    if (!item) continue;
    const hasExplicitBubbleRole = chartType === "bubble" && (
      !!item.valuesSource || !!item.xValuesSource || !!item.bubbleSizeSource
    );
    if (!hasExplicitBubbleRole && item.sourceIndex !== undefined) {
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

/** Line-keyed entries carry their identity; an entry without a style has nothing to keep. */
export function normalizeChartCategoryStyles(
  styles: readonly ChartCategoryStyle[] | undefined,
): ChartCategoryStyle[] | undefined {
  const kept = styles && Array.from(styles).filter((style) => !style?.sourceLine || normalizeChartSeriesStyle(style));
  const lines = kept?.map((style) => normalizeChartRangeReference(style?.sourceLine));
  return normalizeChartSeriesStyles(kept)?.map((style, index) => lines![index] ? { ...style, sourceLine: lines![index] } : style);
}

/** Positional styles from a resolved `categoryIndex -> categoryStyles index` map, for
 * consumers that index by category. Line identities are not copied. */
export function positionChartCategoryStyles<T extends ChartSeriesStyle & { readonly sourceLine?: unknown }>(
  styles: readonly T[] | undefined,
  resolved: Iterable<readonly [number, number]>,
): ChartSeriesStyle[] | undefined {
  const result: ChartSeriesStyle[] = [];
  for (const [categoryIndex, presentationIndex] of resolved) {
    const style = styles?.[presentationIndex];
    if (!style) continue;
    const { sourceLine: _line, ...presentation } = style;
    result[categoryIndex] = presentation;
  }
  return result.length > 0 ? Array.from(result, (style) => style ?? {}) : undefined;
}

export function normalizeChartAxisSpec(
  spec: ChartAxisSpec | undefined,
): ChartAxisSpec | undefined {
  if (!spec) return undefined;
  const axisType = (
    spec.axisType === "auto"
    || spec.axisType === "category"
    || spec.axisType === "date"
    || spec.axisType === "value"
  ) ? spec.axisType : undefined;
  const crossesAt = typeof spec.crossesAt === "number"
    ? normalizeFiniteNumber(spec.crossesAt)
    : (
        spec.crossesAt === "auto"
        || spec.crossesAt === "maximum"
        || spec.crossesAt === "minimum"
        || spec.crossesAt === "zero"
      )
      ? spec.crossesAt
      : undefined;
  const labelRotation = normalizeClampedNumber(spec.labelRotation, -90, 90);
  const logBase = normalizeGreaterThan(spec.logBase, 1);
  const majorGridlines = normalizeChartGridlineStyle(spec.majorGridlines);
  const majorUnit = normalizePositiveNumber(spec.majorUnit);
  const maximum = normalizeFiniteNumber(spec.maximum);
  const minimum = normalizeFiniteNumber(spec.minimum);
  const minorGridlines = normalizeChartGridlineStyle(spec.minorGridlines);
  const minorUnit = normalizePositiveNumber(spec.minorUnit);
  const numberFormat = normalizeOptionalText(spec.numberFormat);
  const position = (
    spec.position === "bottom"
    || spec.position === "left"
    || spec.position === "right"
    || spec.position === "top"
  ) ? spec.position : undefined;
  const title = normalizeChartTextSpec(spec.title);
  const normalized = {
    ...(axisType ? { axisType } : {}),
    ...(crossesAt !== undefined ? { crossesAt } : {}),
    ...(labelRotation !== undefined ? { labelRotation } : {}),
    ...normalizeOptionalBoolean("logarithmic", spec.logarithmic),
    ...(logBase !== undefined ? { logBase } : {}),
    ...(majorGridlines ? { majorGridlines } : {}),
    ...(majorUnit !== undefined ? { majorUnit } : {}),
    ...(maximum !== undefined ? { maximum } : {}),
    ...(minimum !== undefined ? { minimum } : {}),
    ...(minorGridlines ? { minorGridlines } : {}),
    ...(minorUnit !== undefined ? { minorUnit } : {}),
    ...(numberFormat ? { numberFormat } : {}),
    ...(position ? { position } : {}),
    ...normalizeOptionalBoolean("reverse", spec.reverse),
    ...(title ? { title } : {}),
  };
  return hasKeys(normalized) ? normalized : undefined;
}

export function normalizeChartAxesSpec(
  spec: ChartAxesSpec | undefined,
): ChartAxesSpec | undefined {
  if (!spec) return undefined;
  const primaryCategory = normalizeChartAxisSpec(spec.primaryCategory);
  const primaryValue = normalizeChartAxisSpec(spec.primaryValue);
  const secondaryCategory = normalizeChartAxisSpec(spec.secondaryCategory);
  const secondaryValue = normalizeChartAxisSpec(spec.secondaryValue);
  const normalized = {
    ...(primaryCategory ? { primaryCategory } : {}),
    ...(primaryValue ? { primaryValue } : {}),
    ...(secondaryCategory ? { secondaryCategory } : {}),
    ...(secondaryValue ? { secondaryValue } : {}),
  };
  return hasKeys(normalized) ? normalized : undefined;
}

export function normalizeChartLegendSpec(
  spec: ChartLegendSpec | undefined,
): ChartLegendSpec | undefined {
  if (!spec) return undefined;
  const position = (
    spec.position === "bottom"
    || spec.position === "left"
    || spec.position === "right"
    || spec.position === "top"
    || spec.position === "topRight"
  ) ? spec.position : undefined;
  const style = normalizeChartTextStyle(spec.style);
  const normalized = {
    ...normalizeOptionalBoolean("overlay", spec.overlay),
    ...(position ? { position } : {}),
    ...(style ? { style } : {}),
  };
  return hasKeys(normalized) ? normalized : undefined;
}

export function normalizeChartDataLabelsSpec(
  spec: ChartDataLabelsSpec | undefined,
): ChartDataLabelsSpec | undefined {
  if (!spec) return undefined;
  const numberFormat = normalizeOptionalText(spec.numberFormat);
  const position = (
    spec.position === "auto"
    || spec.position === "bestFit"
    || spec.position === "callout"
    || spec.position === "center"
    || spec.position === "insideBase"
    || spec.position === "insideEnd"
    || spec.position === "outsideEnd"
  ) ? spec.position : undefined;
  const separator = typeof spec.separator === "string" ? spec.separator : undefined;
  const style = normalizeChartTextStyle(spec.style);
  const normalized = {
    ...(numberFormat ? { numberFormat } : {}),
    ...(position ? { position } : {}),
    ...(separator !== undefined ? { separator } : {}),
    ...normalizeOptionalBoolean("showCategoryName", spec.showCategoryName),
    ...normalizeOptionalBoolean("showLegendKey", spec.showLegendKey),
    ...normalizeOptionalBoolean("showPercentage", spec.showPercentage),
    ...normalizeOptionalBoolean("showSeriesName", spec.showSeriesName),
    ...normalizeOptionalBoolean("showValue", spec.showValue),
    ...(style ? { style } : {}),
  };
  return hasKeys(normalized) ? normalized : undefined;
}

export function normalizeChartStyleSpec(
  spec: ChartStyleSpec | undefined,
): ChartStyleSpec | undefined {
  if (!spec) return undefined;
  const chartArea = normalizeChartAreaStyle(spec.chartArea);
  const palette = normalizeColorList(spec.palette);
  const plotArea = normalizeChartAreaStyle(spec.plotArea);
  const normalized = {
    ...(chartArea ? { chartArea } : {}),
    ...(palette ? { palette } : {}),
    ...(plotArea ? { plotArea } : {}),
  };
  return hasKeys(normalized) ? normalized : undefined;
}

export function normalizeChartTitleOptions(
  spec: ChartTitleOptions | undefined,
): ChartTitleOptions | undefined {
  if (!spec) return undefined;
  const position = spec.position === "above" || spec.position === "overlay"
    ? spec.position
    : undefined;
  const source = normalizeChartCellReference(spec.source);
  const style = normalizeChartTextStyle(spec.style);
  const normalized = {
    ...(position ? { position } : {}),
    ...(source ? { source } : {}),
    ...(style ? { style } : {}),
  };
  return hasKeys(normalized) ? normalized : undefined;
}

export function cloneChartSpec(
  spec: ChartSheetObjectSpec | undefined,
): ChartSheetObjectSpec | undefined {
  return spec ? normalizeChartSpec(spec) : undefined;
}

export function normalizeChartSpec(
  spec: ChartSheetObjectSpec | undefined,
): ChartSheetObjectSpec {
  const type = normalizeChartType(spec?.type);
  const axes = normalizeChartAxesSpec(spec?.axes);
  const categorySource = normalizeChartRangeReference(spec?.categorySource);
  const categoryStyles = normalizeChartCategoryStyles(spec?.categoryStyles);
  const dataLabelOptions = normalizeChartDataLabelsSpec(spec?.dataLabelOptions);
  const dataOptions = normalizeChartDataOptions(spec?.dataOptions);
  const legend = normalizeChartLegendSpec(spec?.legend);
  const series = normalizeChartSeries(spec?.series, type);
  const seriesStyles = normalizeChartSeriesStyles(spec?.seriesStyles);
  const source = normalizeChartDataSource(spec?.source);
  const style = normalizeChartStyleSpec(spec?.style);
  const title = normalizeOptionalText(spec?.title);
  const titleOptions = normalizeChartTitleOptions(spec?.titleOptions);
  return {
    ...(axes ? { axes } : {}),
    ...(categorySource ? { categorySource } : {}),
    ...(categoryStyles ? { categoryStyles } : {}),
    ...(dataLabelOptions ? { dataLabelOptions } : {}),
    dataLabels: spec?.dataLabels ?? false,
    ...(dataOptions ? { dataOptions } : {}),
    ...(legend ? { legend } : {}),
    ...(spec?.pivotChart && source?.kind === "pivotTableResult"
      ? { pivotChart: true }
      : {}),
    series,
    seriesStyles,
    showCategoryAxis: spec?.showCategoryAxis ?? true,
    showGridlines: spec?.showGridlines ?? true,
    showLegend: spec?.showLegend ?? true,
    showTitle: spec?.showTitle ?? true,
    showValueAxis: spec?.showValueAxis ?? true,
    ...(source ? { source } : {}),
    ...(style ? { style } : {}),
    ...(title ? { title } : {}),
    ...(titleOptions ? { titleOptions } : {}),
    type,
  };
}

function normalizeChartGridlineStyle(
  style: ChartGridlineStyle | undefined,
): ChartGridlineStyle | undefined {
  const line = normalizeChartLineStyle(style?.line);
  return line ? { line } : undefined;
}

function normalizeChartAreaStyle(
  style: ChartAreaStyle | undefined,
): ChartAreaStyle | undefined {
  if (!style) return undefined;
  const fill = normalizeChartFillStyle(style.fill);
  const line = normalizeChartLineStyle(style.line);
  const normalized = {
    ...(fill ? { fill } : {}),
    ...(line ? { line } : {}),
  };
  return hasKeys(normalized) ? normalized : undefined;
}

function normalizeStringList(values: readonly string[] | undefined): string[] | undefined {
  if (!values) return undefined;
  const seen = new Set<string>();
  const normalized: string[] = [];
  for (const value of values) {
    const next = value.trim();
    if (!next || seen.has(next)) continue;
    seen.add(next);
    normalized.push(next);
  }
  return normalized.length > 0 ? normalized : undefined;
}

function normalizeColorList(values: readonly string[] | undefined): string[] | undefined {
  if (!values) return undefined;
  const colors = values.flatMap((value) => {
    const color = normalizeDocumentColor(value);
    return color ? [color] : [];
  });
  return colors.length > 0 ? colors : undefined;
}

function normalizeOptionalBoolean<K extends string>(
  key: K,
  value: boolean | undefined,
): Partial<Record<K, boolean>> {
  return typeof value === "boolean" ? { [key]: value } as Partial<Record<K, boolean>> : {};
}

function normalizeOptionalText(value: string | undefined): string | undefined {
  const normalized = value?.trim();
  return normalized || undefined;
}

function normalizeFiniteNumber(value: number | undefined): number | undefined {
  return typeof value === "number" && Number.isFinite(value) ? value : undefined;
}

function normalizePositiveNumber(value: number | undefined): number | undefined {
  return typeof value === "number" && Number.isFinite(value) && value > 0 ? value : undefined;
}

function normalizeGreaterThan(value: number | undefined, minimum: number): number | undefined {
  return typeof value === "number" && Number.isFinite(value) && value > minimum
    ? value
    : undefined;
}

function normalizeRatio(value: number | undefined): number | undefined {
  return normalizeClampedNumber(value, 0, 1);
}

function normalizeClampedNumber(
  value: number | undefined,
  minimum: number,
  maximum: number,
): number | undefined {
  return typeof value === "number" && Number.isFinite(value)
    ? Math.max(minimum, Math.min(maximum, value))
    : undefined;
}

function hasKeys(value: object): boolean {
  return Object.keys(value).length > 0;
}
