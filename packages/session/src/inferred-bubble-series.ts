import { normalizeBounds } from "@msheet/core/bounds";
import type {
  ChartCellReference,
  ChartDataOptions,
  ChartRangeReference,
  ChartSeriesSpec,
  ChartSheetObjectSpec,
  ResolvedChartData,
} from "@msheet/core/types";

export interface InferredBubbleSeriesContext {
  bubbleSizeSource: ChartRangeReference;
  nameSource?: ChartCellReference;
  sourceIndex: number;
  valuesSource: ChartRangeReference;
  xValuesSource: ChartRangeReference;
}

/**
 * Recover the durable source ranges behind the effective one-series Bubble
 * inference. Resolved cell lists omit hidden and filtered rows, so they cannot
 * safely be used to populate or materialize editor ranges.
 */
export function getInferredBubbleSeriesContext(
  chart: ChartSheetObjectSpec | undefined,
  data: ResolvedChartData,
  seriesIndex: number,
): InferredBubbleSeriesContext | null {
  const series = data.series[seriesIndex];
  const mapping = data.mapping;
  const source = chart?.source;
  if (
    chart?.type !== "bubble"
    || chart.pivotChart
    || source?.kind !== "range"
    || mapping?.orientation !== source.orientation
    || data.series.length !== 1
    || seriesIndex !== 0
    || series?.sourceIndex !== 1
    || !series.xValues
    || !series.bubbleSizes
    || !hasImplicitBubbleSeriesConfiguration(chart.series)
  ) {
    return null;
  }

  const bounds = normalizeBounds(source.range);
  if (source.orientation === "columns") {
    const firstValueRow = bounds.topLeft.row + (mapping.hasSeriesLabels ? 1 : 0);
    const firstValueCol = bounds.topLeft.col + (mapping.hasCategoryLabels ? 1 : 0);
    if (
      firstValueRow > bounds.bottomRight.row
      || firstValueCol + 2 > bounds.bottomRight.col
    ) {
      return null;
    }

    const createSource = (col: number): ChartRangeReference => ({
      range: {
        start: { row: firstValueRow, col },
        end: { row: bounds.bottomRight.row, col },
      },
      sheetId: source.sheetId,
    });
    return {
      bubbleSizeSource: createSource(firstValueCol + 2),
      ...(mapping.hasSeriesLabels
        ? {
            nameSource: {
              cell: { row: bounds.topLeft.row, col: firstValueCol + 1 },
              sheetId: source.sheetId,
            },
          }
        : {}),
      sourceIndex: 1,
      valuesSource: createSource(firstValueCol + 1),
      xValuesSource: createSource(firstValueCol),
    };
  }

  const firstValueRow = bounds.topLeft.row + (mapping.hasCategoryLabels ? 1 : 0);
  const firstValueCol = bounds.topLeft.col + (mapping.hasSeriesLabels ? 1 : 0);
  if (
    firstValueRow + 2 > bounds.bottomRight.row
    || firstValueCol > bounds.bottomRight.col
  ) {
    return null;
  }

  const createSource = (row: number): ChartRangeReference => ({
    range: {
      start: { row, col: firstValueCol },
      end: { row, col: bounds.bottomRight.col },
    },
    sheetId: source.sheetId,
  });
  return {
    bubbleSizeSource: createSource(firstValueRow + 2),
    ...(mapping.hasSeriesLabels
      ? {
          nameSource: {
            cell: { row: firstValueRow + 1, col: bounds.topLeft.col },
            sheetId: source.sheetId,
          },
        }
      : {}),
    sourceIndex: 1,
    valuesSource: createSource(firstValueRow + 1),
    xValuesSource: createSource(firstValueRow),
  };
}

/**
 * Rendering honors chart visibility options, while editing inferred Bubble
 * roles needs the durable source layout even when no data row is visible.
 */
export function getUnfilteredBubbleDataOptions(
  chart: ChartSheetObjectSpec | undefined,
): ChartDataOptions {
  return {
    ...chart?.dataOptions,
    includeFilteredRows: true,
    includeHiddenColumns: true,
    includeHiddenRows: true,
  };
}

function hasImplicitBubbleSeriesConfiguration(
  series: readonly ChartSeriesSpec[] | undefined,
): boolean {
  if (!series) return true;
  return series.length === 3 && series.every((item, index) => (
    item.sourceIndex === index
    && !item.valuesSource
    && !item.xValuesSource
    && !item.bubbleSizeSource
  ));
}
