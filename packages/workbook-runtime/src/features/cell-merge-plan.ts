import { normalizeBounds, doBoundsIntersect, areBoundsEqual } from "@msheet/core/bounds";
import { getMergeTargets, type MergeSelectionMode } from "@msheet/core/merges";
import type { CellRange, MergeRegion, CellCoord } from "@msheet/core/types";
import {ownData, type Immutable} from "../internal/owned-data";
import {storedCellCoordinatesInRange, storedCellFieldsInRange, type CellStore} from "../internal/cell-store";
import type { AuthoredCell, CalculatedCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
const spillPath = ownData(["spill"]);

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
  for (const [, , read] of storedCellFieldsInRange(input.calculated, bounds.topLeft.row, bounds.topLeft.col, bounds.bottomRight.row, bounds.bottomRight.col)) {
    budget.charge("maxCellReads", 1);
    if (read(spillPath)) throw new TypeError("Merge intersects a spilled formula.");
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
    for (const [row, col] of storedCellCoordinatesInRange(input.cells, target.topLeft.row, target.topLeft.col, target.bottomRight.row, target.bottomRight.col)) {
      budget.charge("maxCellReads", 1);
      if (row === target.topLeft.row && col === target.topLeft.col) continue;
      budget.charge("maxMaterializedCells", 1); covered.push({row, col});
    }
    budget.charge("maxMaterializedCells", 1); targets.push(target);
  }
  return {targets, covered};
}

/** Availability reads retain no mutation plan. Target geometry is implicit in
 * the mode, so both overlap checks and covered-content scans visit their
 * respective stored catalogs once instead of once per target. */
export function inspectCellMerge(input: CellMergeInput, range: Immutable<CellRange>, mode: MergeSelectionMode, budget: CalculationBudget) {
  const bounds = validateCellMergeRange(range, input.grid), {topLeft, bottomRight} = bounds;
  const count = mode === "all" ? 1 : mode === "horizontal" ? bottomRight.row - topLeft.row + 1 : bottomRight.col - topLeft.col + 1;
  budget.charge("maxMaterializedCells", count);
  if (mode === "all" ? topLeft.row === bottomRight.row && topLeft.col === bottomRight.col
    : mode === "horizontal" ? topLeft.col === bottomRight.col : topLeft.row === bottomRight.row)
    throw new TypeError("Merge requires more than one cell per target.");
  for (const blocked of input.blocked) {
    budget.charge("maxDependencyEdges", 1);
    if (doBoundsIntersect(bounds, normalizeBounds(blocked))) throw new TypeError("Merge intersects a table or generated result.");
  }
  for (const [, , read] of storedCellFieldsInRange(input.calculated, topLeft.row, topLeft.col, bottomRight.row, bottomRight.col)) {
    budget.charge("maxCellReads", 1);
    if (read(spillPath)) throw new TypeError("Merge intersects a spilled formula.");
  }
  const existing = new Set<number>();
  for (const id in input.merges) {
    if (!Object.hasOwn(input.merges, id)) continue;
    budget.charge("maxDependencyEdges", 1);
    const previous = normalizeBounds(input.merges[id]);
    if (!doBoundsIntersect(bounds, previous)) continue;
    const target = mode === "all" ? bounds : mode === "horizontal"
      ? {topLeft: {row: previous.topLeft.row, col: topLeft.col}, bottomRight: {row: previous.topLeft.row, col: bottomRight.col}}
      : {topLeft: {row: topLeft.row, col: previous.topLeft.col}, bottomRight: {row: bottomRight.row, col: previous.topLeft.col}};
    if (!areBoundsEqual(target, previous)) throw new TypeError("Merge overlaps an existing merge.");
    budget.charge("maxMaterializedCells", 1);
    existing.add(mode === "all" ? 0 : mode === "horizontal" ? previous.topLeft.row : previous.topLeft.col);
  }
  let requiresDiscard = false;
  for (const [row, col] of storedCellCoordinatesInRange(input.cells, topLeft.row, topLeft.col, bottomRight.row, bottomRight.col)) {
    if (existing.has(mode === "all" ? 0 : mode === "horizontal" ? row : col)) continue;
    budget.charge("maxCellReads", 1);
    if (mode === "all" ? row === topLeft.row && col === topLeft.col : mode === "horizontal" ? col === topLeft.col : row === topLeft.row) continue;
    budget.charge("maxMaterializedCells", 1);
    requiresDiscard = true;
  }
  budget.charge("maxMaterializedCells", count - existing.size);
  return {changed: count > existing.size, requiresDiscard};
}
