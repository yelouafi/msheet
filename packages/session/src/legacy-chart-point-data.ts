import type { ChartPointRenderData } from "@msheet/charts";
import type { ChartType, ResolvedChartData } from "@msheet/core/types";

/** Temporary session boundary for consumers migrated to workbook point data.
 * The replacement runtime already returns this shape directly. */
export function legacyChartPointData(data: ResolvedChartData | null, chartType: ChartType = "column"): ChartPointRenderData | null {
  if (!data) return null;
  const categoryIndexes = data.categoryIndexes ?? data.categories.map((_, index) => index);
  return {
    chartType,
    categories: data.categories.map((text, index) => ({index: categoryIndexes[index] ?? index, text})),
    series: data.series.map(series => {
      const type = series.chartType ?? chartType;
      const paired = type === "scatter" || type === "bubble";
      return {
        name: series.name, chartType: type, sourceIndex: series.sourceIndex,
        presentationIndex: series.presentationIndex, semanticKey: series.semanticKey,
        axisGroup: series.axisGroup, color: series.color,
        points: series.values.map((numericValue, index) => ({
          index: series.pointIndexes?.[index] ?? (paired ? index : categoryIndexes[index] ?? index),
          y: {numericValue},
          ...(series.xValues ? {x: {numericValue: series.xValues[index] ?? null}} : {}),
          ...(series.bubbleSizes ? {bubbleSize: {numericValue: series.bubbleSizes[index] ?? null}} : {}),
        })),
      };
    }),
  };
}
