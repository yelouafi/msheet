import type { CellRange } from "@msheet/core/types";
import { doBoundsIntersect, normalizeBounds } from "@msheet/core/bounds";
import { storedCellsInRange, type CellStore } from "../internal/cell-store";
import { ownData, type Immutable } from "../internal/owned-data";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import type { CellInputWrite } from "./cell-input";
import {unionRuleRanges} from "../internal/row-range-permutation";
import type {GeneratedSheet} from "../model/generated-sheet";

/** Plan literal text edits only. The root routes them through ordinary writes,
 * which own protection, validation, table semantics and recalculation. */
export function prepareTrimWhitespace(cells: CellStore<AuthoredCell>, ranges: readonly Immutable<CellRange>[],
  grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget, generated?: Immutable<GeneratedSheet>) {
  if (!Array.isArray(ranges)) throw new TypeError("Expected trim ranges.");
  const coverage = [];
  for (const range of ranges) {
    budget.charge("maxCellReads", 1);
    if (!range?.start || !range.end || range.sheet !== undefined
      || ![range.start.row, range.end.row].every(n => Number.isSafeInteger(n) && n >= 0 && n < grid.rows)
      || ![range.start.col, range.end.col].every(n => Number.isSafeInteger(n) && n >= 0 && n < grid.cols)) throw new TypeError("Trim ranges must be local and inside the worksheet.");
    const {topLeft, bottomRight} = normalizeBounds(range);
    budget.charge("maxMaterializedCells", 1);
    coverage.push({start: {...topLeft}, end: {...bottomRight}});
  }
  const selected = unionRuleRanges(coverage, budget);
  let remaining = 100_000;
  for (const range of selected) {
    const rows = range.end.row - range.start.row + 1, cols = range.end.col - range.start.col + 1;
    if (rows > remaining / cols) throw new TypeError("Whitespace cleanup accepts at most 100,000 selected cells.");
    remaining -= rows * cols;
    for (const region of generated?.regions ?? []) {
      budget.charge("maxCellReads", 1);
      if (doBoundsIntersect(normalizeBounds(range), normalizeBounds(region.range)))
        throw new TypeError("Whitespace cleanup intersects a generated Pivot result.");
    }
  }
  const writes: CellInputWrite[] = [];
  for (const range of selected) {
    const {topLeft, bottomRight} = normalizeBounds(range);
    for (const [row, col, cell] of storedCellsInRange(cells, topLeft.row, topLeft.col, bottomRight.row, bottomRight.col)) {
      budget.charge("maxCellReads", 1);
      if (cell.content.kind !== "literal" || typeof cell.content.value !== "string") continue;
      budget.charge("maxExpressionSteps", cell.content.value.length);
      const input = cell.content.value.replace(/ +/g, " ").replace(/^ | $/g, "");
      if (input === cell.content.value) continue;
      budget.charge("maxMaterializedCells", 1);
      writes.push({row, col, input, interpretation: "text"});
    }
  }
  return ownData(writes);
}
