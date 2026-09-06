import type { ChartDataOptions } from "@msheet/core/types";
import type { PivotChartData } from "../model/pivot-chart-read";
import type { CalculationBudget } from "../model/calculation-limits";
import { ownData, type Immutable } from "../internal/owned-data";
import type { ChartVisibilityQueries } from "./chart-vector-visibility";

/** Drop fully hidden series before intersecting category visibility. Absent
 * semantic intersections have no coordinate and cannot hide another series'
 * category. Original indices, keys and null slots survive projection. */
export function projectPivotChartVisibility(input: Immutable<PivotChartData>, options: Immutable<ChartDataOptions>,
  queries: ChartVisibilityQueries, budget: CalculationBudget): Immutable<PivotChartData> | null {
  budget.charge("maxMaterializedCells", input.categories.length + input.series.length);
  const indices = new Set(input.categories.map(category => category.index)), excluded = new Set<number>();
  const series = [];
  const ask = (read: () => boolean) => {budget.charge("maxDependencyEdges", 1); return read();};
  for (const item of input.series) {
    budget.charge("maxMaterializedCells", item.points.length);
    const hidden: number[] = [];
    let addressable = 0, previous = -1;
    for (const point of item.points) {
      budget.charge("maxCellReads", 1);
      if (!Number.isSafeInteger(point.index) || point.index <= previous || !indices.has(point.index)) throw new TypeError("Invalid PivotChart category alignment.");
      previous = point.index;
      if (!point.cell) continue;
      addressable++;
      const {sheetId, row, col} = point.cell;
      if (options.includeFilteredRows === false && ask(() => queries.isRowFiltered(sheetId, row))
        || options.includeHiddenRows === false && ask(() => queries.isRowHidden(sheetId, row))
        || options.includeHiddenColumns === false && ask(() => queries.isColumnHidden(sheetId, col))) hidden.push(point.index);
    }
    if (addressable > 0 && hidden.length === addressable) continue;
    series.push(item);
    for (const index of hidden) {budget.charge("maxCellReads", 1); excluded.add(index);}
  }
  const categories = input.categories.filter(category => {budget.charge("maxCellReads", 1); return !excluded.has(category.index);});
  if (!series.length || !categories.length) return null;
  return ownData({...input, categories, series: series.map(item => {
    budget.charge("maxMaterializedCells", item.points.length);
    return {...item, points: item.points.filter(point => {budget.charge("maxCellReads", 1); return !excluded.has(point.index);})};
  })});
}
