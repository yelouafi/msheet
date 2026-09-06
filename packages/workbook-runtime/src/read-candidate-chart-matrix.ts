import type { CellRange, ChartDataOptions, ChartSourceOrientation } from "@msheet/core/types";
import type { WorkbookState } from "./model/workbook";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import type { WorkbookReferenceArea } from "./model/reference-read";
import { ownData, type Immutable } from "./internal/owned-data";
import { createCandidateChartReader } from "./create-candidate-chart-reader";
import { projectChartMatrixVisibility } from "./features/chart-matrix-visibility";
import { assembleChartMatrix, type ChartMatrixCell } from "./features/assemble-chart-matrix";

export interface ChartMatrixSelection {
  readonly sheetId: string;
  readonly rows: readonly number[];
  readonly columns: readonly number[];
  /** Exact membership for sparse layouts. Omitted means the full axis product. */
  readonly areas?: readonly Immutable<CellRange>[];
}

/** Read a source owner's ordered worksheet axes. This supports reordered table
 * columns and disjoint row/column spans without reading cells in their gaps.
 * All coordinates are preflighted, including excluded axes. Source-specific
 * header/totals selection belongs to the caller. */
export function readCandidateChartMatrix(state: Immutable<WorkbookState>, selection: Immutable<ChartMatrixSelection>,
  orientation: ChartSourceOrientation, hasHeaderRow: boolean | undefined, options: Immutable<ChartDataOptions>,
  limits: CalculationLimits, budget: CalculationBudget) {
  const reader = createCandidateChartReader(state, limits, budget), size = reader.sheetSize(selection.sheetId);
  budget.charge("maxMaterializedCells", selection.rows.length + selection.columns.length);
  const {sheetId, rows, columns, areas} = ownData(selection);
  for (const [axis, extent] of [[rows, size.rows], [columns, size.cols]] as const) for (const index of axis) {
    budget.charge("maxCellReads", 1);
    if (!Number.isSafeInteger(index) || index < 0 || index >= extent) throw new RangeError("Chart matrix coordinate is outside its worksheet.");
  }
  const count = rows.length * columns.length;
  if (!Number.isSafeInteger(count) || count > limits.maxArrayCells) throw new CalculationLimitError("maxArrayCells");
  budget.charge("maxMaterializedCells", count);
  const references: WorkbookReferenceArea[] = [];
  if (areas) {
    budget.charge("maxMaterializedCells", areas.length);
    for (const range of areas) references.push({sheetId, range});
  } else for (const row of rows) for (const col of columns) {
    const coord = {row, col};
    references.push({sheetId, range: {start: coord, end: coord}});
  }
  const reads = reader.readAreas(references), cellsByPosition = new Map<string, ChartMatrixCell>();
  for (const area of reads) for (const cell of area.cells) {
    budget.charge("maxMaterializedCells", 1);
    budget.charge("maxCellReads", 1);
    cellsByPosition.set(`${cell.row}:${cell.col}`, {sheetId, ...cell});
  }
  const matrix: (ChartMatrixCell | null)[][] = [];
  budget.charge("maxMaterializedCells", rows.length + count);
  for (const row of rows) {
    const cells: (ChartMatrixCell | null)[] = [];
    for (const col of columns) {
      budget.charge("maxCellReads", 1);
      cells.push(cellsByPosition.get(`${row}:${col}`) ?? null);
    }
    matrix.push(cells);
  }
  const layout = assembleChartMatrix(matrix, orientation, hasHeaderRow, budget);
  return projectChartMatrixVisibility(layout, options, reader.visibility, budget);
}
