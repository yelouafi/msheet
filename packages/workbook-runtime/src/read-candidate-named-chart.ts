import type { ChartDataOptions } from "@msheet/core/types";
import type { ChartDataSource } from "./model/chart";
import type { WorkbookState } from "./model/workbook";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import { ownData, type Immutable } from "./internal/owned-data";
import { resolveStaticNamedReference } from "./features/static-named-reference";
import { assembleChartMatrix, type ChartMatrixCell } from "./features/assemble-chart-matrix";
import { projectChartMatrixVisibility } from "./features/chart-matrix-visibility";
import { createCandidateChartReader } from "./create-candidate-chart-reader";

/** Static name areas concatenate along the category axis, in expression order.
 * Unequal blocks occupy sparse slots aligned at their leading edge. Absent
 * intersections have no cell origin. Repetition and cross-sheet provenance survive. */
export function readCandidateNamedChart(input: Immutable<WorkbookState>, chartSheetId: string,
  source: Immutable<Extract<ChartDataSource, {kind: "namedRange"}>>, options: Immutable<ChartDataOptions>,
  limits: CalculationLimits, budget: CalculationBudget) {
  const state = ownData(input);
  const resolved = resolveStaticNamedReference(state.document.namedRanges, state.document.sheets,
    chartSheetId, source.name, budget, undefined, null, source.scope);
  if (resolved.status !== "resolved" || !resolved.areas.length) return null;
  const columns = source.orientation === "columns";
  let crossSize = 0n, categorySize = 0n;
  for (const {range} of resolved.areas) {
    budget.charge("maxCellReads", 1);
    const height = BigInt(range.end.row) - BigInt(range.start.row) + 1n;
    const width = BigInt(range.end.col) - BigInt(range.start.col) + 1n;
    const size = columns ? width : height;
    if (size > crossSize) crossSize = size;
    categorySize += columns ? height : width;
  }
  const areaSize = crossSize * categorySize;
  if (areaSize > BigInt(limits.maxArrayCells)) throw new CalculationLimitError("maxArrayCells");
  budget.charge("maxMaterializedCells", Number(areaSize));
  const height = Number(columns ? categorySize : crossSize), width = Number(columns ? crossSize : categorySize);
  budget.charge("maxMaterializedCells", height);
  const reader = createCandidateChartReader(state, limits, budget), reads = reader.readAreas(resolved.areas);
  const matrix = Array.from({length: height}, () => Array<ChartMatrixCell | null>(width).fill(null));
  let offset = 0;
  for (const area of reads) {
    const blockHeight = area.range.end.row - area.range.start.row + 1, blockWidth = area.range.end.col - area.range.start.col + 1;
    for (let row = 0; row < blockHeight; row++) for (let col = 0; col < blockWidth; col++) {
      budget.charge("maxCellReads", 1);
      matrix[row + (columns ? offset : 0)][col + (columns ? 0 : offset)] = {sheetId: area.sheetId, ...area.cells[row * blockWidth + col]};
    }
    offset += columns ? blockHeight : blockWidth;
  }
  return projectChartMatrixVisibility(assembleChartMatrix(matrix, source.orientation, undefined, budget), options, reader.visibility, budget);
}
