import type { ChartType } from "@msheet/core/types";
import type { ChartSeriesSpec } from "../model/chart";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { ChartMatrixReadModel, ChartMatrixSeries } from "./assemble-chart-matrix";
import type { ChartReferencePoint } from "./chart-reference-vectors";
import { assembleExplicitChartSeries, type ExplicitChartSeriesReadModel } from "./assemble-explicit-chart-series";

export interface IndexedChartSeriesReadModel extends ExplicitChartSeriesReadModel {
  readonly sourceIndex: number;
}

/** Source indices identify authored source series, not offsets in the visible
 * series array. All vectors supplied here have already been visibility-projected
 * by the caller's alignment group. An unresolved index never falls back to a
 * retained valuesSource, which may refer to unrelated cells. */
export function assembleIndexedChartSeries(source: Immutable<ChartMatrixReadModel> | null,
  spec: Immutable<ChartSeriesSpec & {sourceIndex: number}>, presentationIndex: number, defaultType: ChartType,
  auxiliary: {readonly xValues?: readonly Immutable<ChartReferencePoint>[]; readonly bubbleSizes?: readonly Immutable<ChartReferencePoint>[]},
  resolvedName: string | undefined, budget: CalculationBudget): Immutable<IndexedChartSeriesReadModel> | null {
  if (!Number.isSafeInteger(spec.sourceIndex) || spec.sourceIndex < 0) throw new TypeError("Invalid chart source index.");
  let selected: Immutable<ChartMatrixSeries> | undefined;
  for (const series of source?.series ?? []) {
    budget.charge("maxCellReads", 1);
    if (series.sourceIndex !== spec.sourceIndex) continue;
    if (selected) throw new TypeError("Duplicate chart source index.");
    selected = series;
  }
  if (!selected) return null;
  const result = assembleExplicitChartSeries(spec, presentationIndex, defaultType,
    {...auxiliary, values: selected.values}, resolvedName ?? selected.name, budget);
  return ownData({...result, sourceIndex: selected.sourceIndex});
}
