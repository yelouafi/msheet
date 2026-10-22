import {chartSourceLineIdentity} from "../chart-series-source";
import type {ChartSeriesSpec} from "../model/chart";
import type {Immutable} from "../internal/owned-data";
import type {ChartMatrixReadModel} from "./assemble-chart-matrix";
import type {CalculationBudget} from "../model/calculation-limits";
export function resolveChartMatrixSeries(spec: Immutable<ChartSeriesSpec>, matrix: Immutable<ChartMatrixReadModel> | null, budget: CalculationBudget) {
  const identity = spec.sourceLine ? chartSourceLineIdentity(spec.sourceLine, matrix?.orientation) : undefined;
  return matrix?.series.find(series => {
    budget.charge("maxCellReads", 1);
    if (!identity) return spec.sourceIndex !== undefined && series.sourceIndex === spec.sourceIndex;
    let real = false;
    for (const point of series.values) {
      budget.charge("maxCellReads", 1);
      if (point.sheetId !== identity.sheetId || point.row === null || point.col === null) continue;
      real = true;
      if (point[identity.axis] !== identity.coordinate) return false;
    }
    return real;
  });
}
