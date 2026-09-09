import {doBoundsIntersect, normalizeBounds, type RectBounds} from "@msheet/core/bounds";
import type {CellRange, SelectionRange} from "@msheet/core/types";
import {readStoredCell, storedCellsInRange, type CellStore} from "../internal/cell-store";
import type {Immutable} from "../internal/owned-data";
import type {CalculatedCell} from "../model/workbook";
import type {GeneratedSheet} from "../model/generated-sheet";
import type {CalculationBudget} from "../model/calculation-limits";
import type {FillRangeGeometry} from "./fill-range-geometry";
import {getRemainingRuleRanges} from "./range-transfer-coverage";

/** Validate successful destinations as a union: a complete overwritten spill
 * may span several series lanes, while skipped holes remain protected. */
export function validateFillRangeOwners(sheet: {readonly rows: number; readonly cols: number;
  readonly merges: Readonly<Record<string, Immutable<CellRange>>>;
  readonly calculated: CellStore<CalculatedCell>; readonly generated?: Immutable<GeneratedSheet>},
  geometry: Immutable<FillRangeGeometry>, targets: readonly Immutable<RectBounds>[], budget: CalculationBudget) {
  if (!targets.length) return;
  for (const id in sheet.merges) if (Object.hasOwn(sheet.merges, id)) {
    budget.charge("maxCellReads", 1);
    const bounds = normalizeBounds(sheet.merges[id]);
    if (doBoundsIntersect(geometry.source, bounds)) throw new TypeError("Fill source intersects merged cells.");
    for (const target of targets) {
      budget.charge("maxExpressionSteps", 1);
      if (doBoundsIntersect(target, bounds)) throw new TypeError("Fill destination intersects merged cells.");
    }
  }
  for (const region of sheet.generated?.regions ?? []) {
    budget.charge("maxCellReads", 1);
    const bounds = normalizeBounds(region.range);
    for (const target of targets) {
      budget.charge("maxExpressionSteps", 1);
      if (doBoundsIntersect(target, bounds)) throw new TypeError("Fill destination intersects a generated Pivot result.");
    }
  }
  const checked = new Set<string>();
  for (const target of targets) for (const [, , cell] of storedCellsInRange(sheet.calculated,
    target.topLeft.row, target.topLeft.col, target.bottomRight.row, target.bottomRight.col,
    () => budget.charge("maxCellReads", 1))) {
    if (cell.spill?.kind !== "child") continue;
    const anchor = cell.spill.anchor, key = `${anchor.row}:${anchor.col}`;
    if (checked.has(key)) continue;
    budget.charge("maxCellReads", 1);
    const owner = readStoredCell(sheet.calculated, anchor.row, anchor.col), spill = owner.present ? owner.value.spill : undefined;
    if (spill?.kind !== "anchor") throw new TypeError("Fill destination contains an orphaned spill child.");
    let remaining: readonly Immutable<SelectionRange>[] = [{start: anchor,
      end: {row: anchor.row + spill.height - 1, col: anchor.col + spill.width - 1}}];
    for (const area of targets) {
      if (!remaining.length) break;
      budget.charge("maxExpressionSteps", 1);
      remaining = getRemainingRuleRanges(remaining, sheet, area, budget);
    }
    if (remaining.length) throw new TypeError("Fill destination must contain the complete overwritten spill footprint.");
    budget.charge("maxMaterializedCells", 1); checked.add(key);
  }
}
