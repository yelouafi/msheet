import { chartPointCell } from "./chart-reference-vectors";
import type { ChartDataOptions } from "@msheet/core/types";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { ChartMatrixReadModel, ChartMatrixSeries } from "./assemble-chart-matrix";
import type { ChartVisibilityQueries } from "./chart-vector-visibility";

/** Visibility projects an established source layout. It cannot reinterpret
 * labels, renumber source series, or compact original point indices. Label-only
 * axes remain metadata even when their worksheet row/column is hidden. */
export function projectChartMatrixVisibility(input: Immutable<ChartMatrixReadModel> | null,
  options: Immutable<ChartDataOptions>, queries: ChartVisibilityQueries, budget: CalculationBudget): Immutable<ChartMatrixReadModel> | null {
  if (!input) return null;
  if (options.includeFilteredRows !== false && options.includeHiddenRows !== false && options.includeHiddenColumns !== false) {
    // Preserve input validation even when no visibility projection is requested.
    for (const item of input.series) {
      if (item.values.length !== input.categories.length) throw new TypeError("Chart matrix series must align with categories.");
      for (let index = 0; index < item.values.length; index++) {
        budget.charge("maxCellReads", 1);
        if (item.values[index].index !== index) throw new TypeError("Chart matrix visibility requires original source positions.");
        chartPointCell(item.values[index]);
      }
    }
    budget.charge("maxMaterializedCells", input.categories.length + input.series.length);
    return input.series.length && input.categories.length ? ownData(input) : null;
  }
  const columns = input.orientation === "columns";
  const ask = (read: () => boolean) => {budget.charge("maxDependencyEdges", 1); return read();};
  const rowExcluded = (sheetId: string, row: number) =>
    options.includeFilteredRows === false && ask(() => queries.isRowFiltered(sheetId, row))
    || options.includeHiddenRows === false && ask(() => queries.isRowHidden(sheetId, row));
  const colExcluded = (sheetId: string, col: number) =>
    options.includeHiddenColumns === false && ask(() => queries.isColumnHidden(sheetId, col));
  budget.charge("maxMaterializedCells", input.categories.length + input.series.length);
  const mask = Array<boolean>(input.categories.length).fill(true), series: Immutable<ChartMatrixSeries>[] = [];
  for (const item of input.series) {
    let excluded = false;
    if (item.values.length !== mask.length) throw new TypeError("Chart matrix series must align with categories.");
    for (let index = 0; index < item.values.length; index++) {
      budget.charge("maxCellReads", 1);
      const point = item.values[index];
      if (point.index !== index) throw new TypeError("Chart matrix visibility requires original source positions.");
      const source = chartPointCell(point);
      if (source && (columns ? colExcluded(source.sheetId, source.col) : rowExcluded(source.sheetId, source.row))) excluded = true;
    }
    if (excluded) continue;
    series.push(item);
    for (const point of item.values) {
      budget.charge("maxCellReads", 1);
      const source = chartPointCell(point);
      if (source && mask[point.index] && (columns ? rowExcluded(source.sheetId, source.row) : colExcluded(source.sheetId, source.col))) mask[point.index] = false;
    }
  }
  if (!series.length || !mask.some(Boolean)) return null;
  budget.charge("maxMaterializedCells", input.categories.length);
  const categories = input.categories.filter((_, index) => {budget.charge("maxCellReads", 1); return mask[index];});
  return ownData({...input, categories, series: series.map(item => {
    budget.charge("maxMaterializedCells", item.values.length);
    return {...item, values: item.values.filter(point => {budget.charge("maxCellReads", 1); return mask[point.index];})};
  })});
}
