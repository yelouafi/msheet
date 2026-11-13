import {doBoundsIntersect, normalizeBounds, type RectBounds} from "@msheet/core/bounds";
import type {CellCoord, CellRange} from "@msheet/core/types";
import {readStoredCell, storedCellsInRange, type CellStore} from "../internal/cell-store";
import type {Immutable} from "../internal/owned-data";
import type {CalculatedCell} from "../model/workbook";
import type {GeneratedSheet} from "../model/generated-sheet";
import type {CalculationBudget} from "../model/calculation-limits";
import {getCopyRangeGeometry} from "./copy-range-geometry";
import {getRemainingRuleRanges} from "./range-transfer-coverage";
type Sheet = {readonly rows: number; readonly cols: number; readonly merges: Readonly<Record<string, Immutable<CellRange>>>};

/** Ownership guards run against the original destination, before any source
 * materialization or writes. Protection and table semantics are root participants. */
export function validateCopyRangeOwners(source: Sheet, destination: Sheet & {
  readonly calculated: CellStore<CalculatedCell>; readonly generated?: Immutable<GeneratedSheet>;
}, bounds: Immutable<RectBounds>, start: Readonly<CellCoord>, budget: CalculationBudget,
  destinationCoverage?: readonly Immutable<RectBounds>[]): void {
  const {end} = getCopyRangeGeometry(source, destination, bounds, start);
  const target = {topLeft: start, bottomRight: end};
  for (const [sheet, area] of [[source, bounds], [destination, target]] as const) {
    for (const id in sheet.merges) if (Object.hasOwn(sheet.merges, id)) {
      budget.charge("maxCellReads", 1);
      if (doBoundsIntersect(area, normalizeBounds(sheet.merges[id]))) throw new TypeError("Range copy intersects merged cells.");
    }
  }
  for (const region of destination.generated?.regions ?? []) {
    budget.charge("maxCellReads", 1);
    if (doBoundsIntersect(target, normalizeBounds(region.range))) throw new TypeError("Range copy destination intersects a generated Pivot result.");
  }
  validateCopyDestinationSpills(destination, target, budget, destinationCoverage);
}

/** Ordinary and whole-axis special paste share geometric spill coverage, including
 * calculated children without authored records. */
export function validateCopyDestinationSpills(destination: {
  readonly rows: number; readonly cols: number; readonly calculated: CellStore<CalculatedCell>;
}, target: Immutable<RectBounds>, budget: CalculationBudget, destinationCoverage?: readonly Immutable<RectBounds>[]): void {
  const start = target.topLeft, end = target.bottomRight;
  const coverageGrid = {rows: destination.rows, cols: destination.cols};
  for (const area of destinationCoverage ?? []) {
    budget.charge("maxExpressionSteps", 1);
    coverageGrid.rows = Math.max(coverageGrid.rows, area.bottomRight.row + 1);
    coverageGrid.cols = Math.max(coverageGrid.cols, area.bottomRight.col + 1);
  }
  const checked = new Set<string>();
  for (const [, , cell] of storedCellsInRange(destination.calculated, start.row, start.col, end.row, end.col,
    () => budget.charge("maxCellReads", 1))) {
    if (cell.spill?.kind !== "child") continue;
    const {anchor} = cell.spill, key = `${anchor.row}:${anchor.col}`;
    if (checked.has(key)) continue;
    budget.charge("maxCellReads", 1);
    const owner = readStoredCell(destination.calculated, anchor.row, anchor.col);
    const spill = owner.present ? owner.value.spill : undefined;
    if (spill?.kind !== "anchor")
      throw new TypeError("Range copy destination must contain the complete overwritten spill footprint.");
    let remaining: readonly Immutable<CellRange>[] = [{start: anchor,
      end: {row: anchor.row + spill.height - 1, col: anchor.col + spill.width - 1}}];
    for (const area of destinationCoverage ?? [target]) {
      if (!remaining.length) break;
      budget.charge("maxExpressionSteps", 1);
      remaining = getRemainingRuleRanges(remaining, coverageGrid, area, budget);
    }
    if (remaining.length) throw new TypeError("Range copy destination must contain the complete overwritten spill footprint.");
    budget.charge("maxMaterializedCells", 1); checked.add(key);
  }
}
