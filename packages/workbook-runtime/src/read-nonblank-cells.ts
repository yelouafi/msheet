import type {PreparedNonBlankCellFilter} from "./nonblank-cell-filter";
import type { CellRange } from "@msheet/core/types";
import { storedCellsInRange, type CellStore } from "./internal/cell-store";
import { ownData, type Immutable } from "./internal/owned-data";
import { readCandidateCell } from "./features/candidate-cell";
import { storeDomainData } from "./model/domain-data";
import { CalculationLimitError, type CalculationBudget } from "./model/calculation-limits";
import type { WorkbookCellEntry } from "./create-workbook-snapshot";

/** Sparse content-layer union. Blank generated regions suppress authored content
 * through the same candidate reader used by dense reads; no region expansion. */
export function readNonBlankCells(source: Parameters<typeof readCandidateCell>[0],
  ranges: readonly Immutable<CellRange>[], maxCells: number, budget: CalculationBudget, filter?: PreparedNonBlankCellFilter): readonly WorkbookCellEntry[] {
  const visited = new Set<string>(), entries: WorkbookCellEntry[] = [];
  const chargeTraversal = () => budget.charge("maxExpressionSteps", 1);
  const layers: CellStore<unknown>[] = [source.cells, source.calculated, source.generated?.cells ?? null];
  for (const range of ranges) {
    budget.charge("maxExpressionSteps", 1);
    const top = Math.min(range.start.row, range.end.row), bottom = Math.max(range.start.row, range.end.row);
    const left = Math.min(range.start.col, range.end.col), right = Math.max(range.start.col, range.end.col);
    for (const [index, layer] of layers.entries()) for (const [row, col] of (filter?.cells(index, top, left, bottom, right) ?? storedCellsInRange(layer, top, left, bottom, right, chargeTraversal))) {
      budget.charge("maxExpressionSteps", 1);
      const key = `${row}:${col}`;
      if (visited.has(key)) continue;
      budget.charge("maxMaterializedCells", 1);
      visited.add(key);
      const cell = readCandidateCell(source, row, col, budget);
      if (!cell || cell.value === null || filter && !filter.matches(row, col, cell)) continue;
      if (entries.length >= maxCells) throw new CalculationLimitError("maxArrayCells");
      entries.push({row, col, cell: storeDomainData(cell)});
    }
  }
  entries.sort((a, b) => {
    budget.charge("maxExpressionSteps", 1);
    return a.row - b.row || a.col - b.col;
  });
  return ownData(entries);
}
