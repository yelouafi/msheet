import type { CellRange } from "@msheet/core/types";
import { normalizeBounds } from "@msheet/core/bounds";
import { storedCellsInRange, type CellStore } from "../internal/cell-store";
import { ownData, type Immutable } from "../internal/owned-data";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import type { CellInputWrite } from "./cell-input";

/** Plan literal text edits only. The root routes them through ordinary writes,
 * which own protection, validation, table semantics and recalculation. */
export function prepareTrimWhitespace(cells: CellStore<AuthoredCell>, ranges: readonly Immutable<CellRange>[],
  grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget) {
  if (!Array.isArray(ranges)) throw new TypeError("Expected trim ranges.");
  const seen = new Set<string>(), writes: CellInputWrite[] = [];
  for (const range of ranges) {
    budget.charge("maxCellReads", 1);
    if (!range?.start || !range.end || range.sheet !== undefined
      || ![range.start.row, range.end.row].every(n => Number.isSafeInteger(n) && n >= 0 && n < grid.rows)
      || ![range.start.col, range.end.col].every(n => Number.isSafeInteger(n) && n >= 0 && n < grid.cols)) throw new TypeError("Trim ranges must be local and inside the worksheet.");
    const {topLeft, bottomRight} = normalizeBounds(range);
    for (const [row, col, cell] of storedCellsInRange(cells, topLeft.row, topLeft.col, bottomRight.row, bottomRight.col)) {
      budget.charge("maxCellReads", 1);
      if (cell.content.kind !== "literal" || typeof cell.content.value !== "string") continue;
      const key = `${row}:${col}`;
      if (seen.has(key)) continue;
      budget.charge("maxMaterializedCells", 1); seen.add(key);
      budget.charge("maxExpressionSteps", cell.content.value.length);
      const input = cell.content.value.replace(/ +/g, " ").replace(/^ | $/g, "");
      if (input === cell.content.value) continue;
      budget.charge("maxMaterializedCells", 1);
      writes.push({row, col, input, interpretation: "text"});
    }
  }
  return ownData(writes);
}
