import { normalizeBounds } from "@msheet/core/bounds";
import type {
  ChartRangeReference,
  ChartSeriesSpec,
  ChartSheetObjectSpec,
  ResolvedChartData,
} from "@msheet/core/types";

export interface InferredBubbleSeriesContext {
  bubbleSizeSource: ChartRangeReference;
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
    || source.orientation !== "columns"
    || mapping?.orientation !== "columns"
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
    sourceIndex: 1,
    valuesSource: createSource(firstValueCol + 1),
    xValuesSource: createSource(firstValueCol),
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
