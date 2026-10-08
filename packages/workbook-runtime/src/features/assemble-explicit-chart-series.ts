import type { ChartType } from "@msheet/core/types";
import type { ChartSeriesSpec } from "../model/chart";
import type { ChartReferencePoint } from "./chart-reference-vectors";
import type { CalculationBudget } from "../model/calculation-limits";
import { ownData, type Immutable } from "../internal/owned-data";

export interface ChartSeriesPoint {
  readonly index: number;
  readonly y: Immutable<ChartReferencePoint>;
  readonly x?: Immutable<ChartReferencePoint>;
  readonly bubbleSize?: Immutable<ChartReferencePoint>;
}
export interface ExplicitChartSeriesReadModel {
  readonly name: string;
  readonly presentationIndex: number;
  readonly chartType: ChartType;
  readonly axisGroup?: ChartSeriesSpec["axisGroup"];
  readonly color?: string;
  readonly semanticKey?: string;
  readonly points: readonly Immutable<ChartSeriesPoint>[];
}

/** Semantic point assembly after visibility. Auxiliary samples join by original
 * logical index, never by array offset. Resolved scatter/bubble X vectors restrict
 * the output to surviving X/Y pairs; missing sizes remain absent on their point. */
export function assembleExplicitChartSeries(spec: Immutable<ChartSeriesSpec>, presentationIndex: number, defaultType: ChartType,
  sources: {readonly values: readonly Immutable<ChartReferencePoint>[];
    readonly xValues?: readonly Immutable<ChartReferencePoint>[]; readonly bubbleSizes?: readonly Immutable<ChartReferencePoint>[]},
  resolvedName: string | undefined, budget: CalculationBudget): Immutable<ExplicitChartSeriesReadModel> {
  if (!Number.isSafeInteger(presentationIndex) || presentationIndex < 0) throw new TypeError("Invalid chart series presentation index.");
  const indexed = (points: readonly Immutable<ChartReferencePoint>[] | undefined) => {
    if (points === undefined) return undefined;
    budget.charge("maxMaterializedCells", points.length);
    const result = new Map<number, Immutable<ChartReferencePoint>>();
    let previous = -1;
    for (const point of points) {
      budget.charge("maxCellReads", 1);
      if (!Number.isSafeInteger(point.index) || point.index <= previous) throw new TypeError("Chart source positions must be ordered and unique.");
      previous = point.index; result.set(point.index, point);
    }
    return result;
  };
  const yValues = indexed(sources.values)!, xValues = indexed(sources.xValues), sizes = indexed(sources.bubbleSizes);
  if (spec.xValuesSource && xValues === undefined || spec.bubbleSizeSource && sizes === undefined)
    throw new TypeError("Missing explicit chart series source read.");
  const chartType = spec.chartType ?? defaultType;
  const pairedX = (chartType === "scatter" || chartType === "bubble") && xValues !== undefined;
  const points: ChartSeriesPoint[] = [];
  for (const [index, y] of yValues) {
    budget.charge("maxCellReads", 1);
    const x = xValues?.get(index), bubbleSize = sizes?.get(index);
    if (pairedX && !x) continue;
    budget.charge("maxMaterializedCells", 1);
    points.push({index, y, ...(x ? {x} : {}), ...(bubbleSize ? {bubbleSize} : {})});
  }
  const color = spec.color ?? spec.style?.color ?? spec.style?.fill?.color ?? spec.style?.line?.color;
  const name = spec.name ?? resolvedName ?? `Series ${presentationIndex + 1}`;
  budget.charge("maxExpressionSteps", name.length + (color?.length ?? 0) + (spec.semanticKey?.length ?? 0));
  return ownData({name, presentationIndex, chartType, points,
    ...(spec.semanticKey === undefined ? {} : {semanticKey: spec.semanticKey}),
    ...(spec.axisGroup ? {axisGroup: spec.axisGroup} : {}), ...(color ? {color} : {})});
}
