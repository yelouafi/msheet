import { normalizeBounds, doBoundsIntersect, areBoundsEqual } from "@msheet/core/bounds";
import { getMergeTargets, type MergeSelectionMode } from "@msheet/core/merges";
import type { CellRange, MergeRegion, CellCoord } from "@msheet/core/types";
import type { Immutable } from "../internal/owned-data";
import { storedCellsInRange, type CellStore } from "../internal/cell-store";
import type { AuthoredCell, CalculatedCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

export interface CellMergeInput {
  readonly cells: CellStore<AuthoredCell>; readonly calculated: CellStore<CalculatedCell>;
  readonly merges: Readonly<Record<string, Immutable<MergeRegion>>>;
  readonly blocked: Iterable<Immutable<CellRange>>;
  readonly grid: {readonly rows: number; readonly cols: number};
}
export function validateCellMergeRange(range: Immutable<CellRange>, grid: CellMergeInput["grid"]) {
  if (!range?.start || !range.end || range.sheet !== undefined
    || ![range.start.row, range.end.row, range.start.col, range.end.col].every(n => Number.isSafeInteger(n) && n >= 0)
    || Math.max(range.start.row, range.end.row) >= grid.rows || Math.max(range.start.col, range.end.col) >= grid.cols)
    throw new TypeError("Merge range must be local and inside its worksheet.");
  return normalizeBounds(range);
}

/** Shared read-only eligibility analysis. No editor, mutation or workbook owner
 * participates; command preparation and snapshot inspection consume this plan. */
export function planCellMerge(input: CellMergeInput, range: Immutable<CellRange>, mode: MergeSelectionMode, budget: CalculationBudget) {
  const bounds = validateCellMergeRange(range, input.grid);
  if (!["all", "horizontal", "vertical"].includes(mode)) throw new TypeError("Invalid merge mode.");
  const count = mode === "all" ? 1 : mode === "horizontal" ? bounds.bottomRight.row - bounds.topLeft.row + 1 : bounds.bottomRight.col - bounds.topLeft.col + 1;
  budget.charge("maxMaterializedCells", count);
  const candidates = getMergeTargets(bounds, mode);
  if (!candidates.length) throw new TypeError("Merge requires more than one cell per target.");
  for (const blocked of input.blocked) {
    budget.charge("maxDependencyEdges", 1);
    if (doBoundsIntersect(bounds, normalizeBounds(blocked))) throw new TypeError("Merge intersects a table or generated result.");
  }
  for (const [, , cell] of storedCellsInRange(input.calculated, bounds.topLeft.row, bounds.topLeft.col, bounds.bottomRight.row, bounds.bottomRight.col)) {
    budget.charge("maxCellReads", 1);
    if (cell.spill) throw new TypeError("Merge intersects a spilled formula.");
  }
  const targets: typeof candidates = [], covered: CellCoord[] = [];
  for (const target of candidates) {
    let existing = false;
    for (const id in input.merges) {
      if (!Object.hasOwn(input.merges, id)) continue;
      budget.charge("maxDependencyEdges", 1);
      const previous = normalizeBounds(input.merges[id]);
      if (!doBoundsIntersect(target, previous)) continue;
      if (!areBoundsEqual(target, previous)) throw new TypeError("Merge overlaps an existing merge.");
      existing = true;
    }
    if (existing) continue;
    for (const [row, col] of storedCellsInRange(input.cells, target.topLeft.row, target.topLeft.col, target.bottomRight.row, target.bottomRight.col)) {
      budget.charge("maxCellReads", 1);
      if (row === target.topLeft.row && col === target.topLeft.col) continue;
      budget.charge("maxMaterializedCells", 1); covered.push({row, col});
    }
    budget.charge("maxMaterializedCells", 1); targets.push(target);
  }
  return {targets, covered};
}
