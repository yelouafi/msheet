import type { ChartDataOptions } from "@msheet/core/types";
import { chartPointCell, type ChartReferencePoint } from "./chart-reference-vectors";
import type { CalculationBudget } from "../model/calculation-limits";
import { ownData, type Immutable } from "../internal/owned-data";

export interface ChartVisibilityQueries {
  isRowFiltered(sheetId: string, row: number): boolean;
  isRowHidden(sheetId: string, row: number): boolean;
  isColumnHidden(sheetId: string, col: number): boolean;
}

/** Project one chart alignment group. Equal-length vectors share the intersection
 * of their visibility masks; different lengths retain separate masks for the
 * final chart assembler's length policy. Never renumber surviving source points. */
export function projectChartVectorVisibility(vectors: readonly (readonly Immutable<ChartReferencePoint>[])[],
  options: Immutable<ChartDataOptions>, queries: ChartVisibilityQueries, budget: CalculationBudget) {
  if (options.includeFilteredRows !== false && options.includeHiddenRows !== false && options.includeHiddenColumns !== false) {
    budget.charge("maxMaterializedCells", vectors.length);
    for (const vector of vectors) {
      budget.charge("maxMaterializedCells", vector.length);
      for (let index = 0; index < vector.length; index++) {
        budget.charge("maxCellReads", 1);
        if (vector[index].index !== index) throw new TypeError("Chart visibility requires unprojected source positions.");
        chartPointCell(vector[index]);
      }
    }
    return ownData(vectors);
  }
  const masks = new Map<number, boolean[]>();
  for (const vector of vectors) {
    budget.charge("maxMaterializedCells", vector.length);
    let mask = masks.get(vector.length);
    if (!mask) {mask = Array<boolean>(vector.length).fill(true); masks.set(vector.length, mask);}
    for (let index = 0; index < vector.length; index++) {
      const point = vector[index];
      budget.charge("maxCellReads", 1);
      if (point.index !== index) throw new TypeError("Chart visibility requires unprojected source positions.");
      if (!mask[index]) continue;
      const source = chartPointCell(point);
      if (!source) continue;
      const ask = (read: () => boolean) => {budget.charge("maxDependencyEdges", 1); return read();};
      if (options.includeFilteredRows === false && ask(() => queries.isRowFiltered(source.sheetId, source.row))
        || options.includeHiddenRows === false && ask(() => queries.isRowHidden(source.sheetId, source.row))
        || options.includeHiddenColumns === false && ask(() => queries.isColumnHidden(source.sheetId, source.col))) mask[index] = false;
    }
  }
  budget.charge("maxMaterializedCells", vectors.length);
  return ownData(vectors.map(vector => {
    const mask = masks.get(vector.length)!;
    const selected: Immutable<ChartReferencePoint>[] = [];
    for (let index = 0; index < vector.length; index++) {
      budget.charge("maxCellReads", 1);
      if (mask[index]) {budget.charge("maxMaterializedCells", 1); selected.push(vector[index]);}
    }
    return selected;
  }));
}
