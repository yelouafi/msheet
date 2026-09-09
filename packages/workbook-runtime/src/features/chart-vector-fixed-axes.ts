import type {ChartDataOptions} from "@msheet/core/types";
import {chartPointCell, type ChartReferencePoint} from "./chart-reference-vectors";
import type {ChartVisibilityQueries} from "./chart-vector-visibility";
import type {CalculationBudget} from "../model/calculation-limits";
import type {Immutable} from "../internal/owned-data";

/** A hidden fixed axis excludes this role's series, not shared category positions. */
export function chartVectorFixedAxesIncluded(vector: readonly Immutable<ChartReferencePoint>[],
  options: Immutable<ChartDataOptions>, queries: ChartVisibilityQueries, budget: CalculationBudget): boolean {
  if (!vector.length || options.includeFilteredRows !== false && options.includeHiddenRows !== false && options.includeHiddenColumns !== false) return true;
  const first = chartPointCell(vector[0]);
  if (!first) return true;
  let fixedRow = true, fixedColumn = true;
  for (const point of vector) {
    budget.charge("maxCellReads", 1);
    const cell = chartPointCell(point);
    fixedRow &&= cell !== null && cell.sheetId === first.sheetId && cell.row === first.row;
    fixedColumn &&= cell !== null && cell.sheetId === first.sheetId && cell.col === first.col;
  }
  const ask = (read: () => boolean) => {budget.charge("maxDependencyEdges", 1); return read();};
  return !(fixedColumn && options.includeHiddenColumns === false && ask(() => queries.isColumnHidden(first.sheetId, first.col))
    || fixedRow && options.includeHiddenRows === false && ask(() => queries.isRowHidden(first.sheetId, first.row))
    || fixedRow && options.includeFilteredRows === false && ask(() => queries.isRowFiltered(first.sheetId, first.row)));
}
