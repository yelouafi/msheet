import {chartSourceLineIdentity, chartSourceLineMatchesPoints} from "../chart-series-source";
import type {ChartSeriesSpec} from "../model/chart";
import type {Immutable} from "../internal/owned-data";
import type {ChartMatrixReadModel} from "./assemble-chart-matrix";
import type {CalculationBudget} from "../model/calculation-limits";
export function resolveChartMatrixSeries(spec: Immutable<ChartSeriesSpec>, matrix: Immutable<ChartMatrixReadModel> | null, budget: CalculationBudget) {
  if (spec.sourceLine && !matrix) return undefined;
  const identity = spec.sourceLine && matrix ? chartSourceLineIdentity(spec.sourceLine, matrix.orientation) : undefined;
  if (spec.sourceLine && !identity) return undefined;
  return matrix?.series.find(series => {
    budget.charge("maxCellReads", 1);
    return identity ? chartSourceLineMatchesPoints(identity, series.values, () => budget.charge("maxCellReads", 1))
      : spec.sourceIndex !== undefined && series.sourceIndex === spec.sourceIndex;
  });
}
