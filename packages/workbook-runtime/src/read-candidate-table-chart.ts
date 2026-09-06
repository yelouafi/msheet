import type { ChartDataOptions } from "@msheet/core/types";
import type { ChartDataSource } from "./model/chart";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import { ownData, type Immutable } from "./internal/owned-data";
import { readCandidateChartMatrix } from "./read-candidate-chart-matrix";

type TableChartSource = Extract<ChartDataSource, {kind: "table"}>;

/** Resolve durable table column identities against the captured version. Explicit
 * column order and repetition are meaningful. Missing owners/columns are an
 * unresolved source, never a partially assembled chart of different columns. */
export function readCandidateTableChart(input: Immutable<WorkbookState>, source: Immutable<TableChartSource>,
  options: Immutable<ChartDataOptions>, limits: CalculationLimits, budget: CalculationBudget) {
  const state = ownData(input);
  if (!Object.hasOwn(state.document.tables, source.tableId)) return null;
  const table = state.document.tables[source.tableId];
  budget.charge("maxMaterializedCells", table.columns.length + (source.columnIds?.length ?? 0));
  budget.charge("maxCellReads", table.columns.length);
  const byId = new Map(table.columns.map(column => [column.id, column]));
  const selected = source.columnIds === undefined
    ? [...table.columns].sort((a, b) => {budget.charge("maxExpressionSteps", 1); return a.index - b.index;})
    : source.columnIds.map(id => {budget.charge("maxCellReads", 1); return byId.get(id);});
  if (selected.some(column => column === undefined)) return null;
  const top = Math.min(table.range.start.row, table.range.end.row);
  const left = Math.min(table.range.start.col, table.range.end.col);
  const bottom = Math.max(table.range.start.row, table.range.end.row) - (table.showTotals && !source.includeTotals ? 1 : 0);
  if (bottom < top || table.hasHeaders && bottom === top || !selected.length) return null;
  const rowCount = bottom - top + 1;
  budget.charge("maxMaterializedCells", rowCount + selected.length);
  const rows = Array.from({length: rowCount}, (_, i) => top + i);
  const columns = selected.map(column => left + column!.index);
  return readCandidateChartMatrix(state, {sheetId: table.sheetId, rows, columns}, source.orientation,
    table.hasHeaders, options, limits, budget);
}
