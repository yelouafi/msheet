import type {CellCoord, CellRange} from "@msheet/core/types";
import type {RectBounds} from "@msheet/core/bounds";
import type {AuthoredConditionalFormatRule, AuthoredDataValidationRule} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {getCopyRangeGeometry} from "./copy-range-geometry";
import {getCopiedRuleRanges, getRemainingRuleRanges} from "./range-transfer-coverage";

type Rule = Immutable<AuthoredDataValidationRule> | Immutable<AuthoredConditionalFormatRule>;
type Sheet = {readonly id: string; readonly rows: number; readonly cols: number};
export interface MoveRulePlacement<T extends Rule> {
  /** Original rule, including historical formula basis. Never reconstructed from coverage. */
  readonly rule: T;
  readonly id: string;
  readonly sheetId: string;
  readonly ranges: readonly Immutable<CellRange>[];
  readonly kind: "retained" | "moved";
}

/** Placement only: formula/range-reference replay is a required later participant.
 * Same-sheet retained and moved pieces keep one identity/population. A cross-sheet
 * split keeps the source identity and allocates one new destination identity. */
export function moveRangeRulePlacements<T extends Rule>(sourceRules: readonly T[], targetRules: readonly T[],
  source: Sheet, target: Sheet, bounds: Immutable<RectBounds>, start: Readonly<CellCoord>, nextRule: number,
  occupiedIds: Iterable<string>, budget: CalculationBudget) {
  const {end} = getCopyRangeGeometry(source, target, bounds, start);
  if (!Number.isSafeInteger(nextRule) || nextRule < 1) throw new TypeError("Invalid move rule identity cursor.");
  const sameSheet = source.id === target.id;
  if (sameSheet && sourceRules !== targetRules) throw new TypeError("Same-sheet rule movement requires one captured collection.");
  const occupied = new Set<string>();
  for (const id of occupiedIds) {
    budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1);
    if (!id) throw new TypeError("Invalid occupied rule identity.");
    occupied.add(id);
  }
  const placements: MoveRulePlacement<T>[] = [];
  const emit = (rule: T, id: string, sheetId: string, ranges: readonly Immutable<CellRange>[], kind: "retained" | "moved") => {
    if (!ranges.length) return;
    budget.charge("maxMaterializedCells", 1); placements.push({rule, id, sheetId, ranges, kind});
  };
  const overwritten = {topLeft: start, bottomRight: end};
  if (!sameSheet) for (const rule of targetRules) {
    budget.charge("maxCellReads", 1);
    // Pivot-scoped coverage belongs to its generated owner and must not be trimmed.
    const ranges = "scope" in rule && rule.scope ? rule.ranges : getRemainingRuleRanges(rule.ranges, target, overwritten, budget);
    emit(rule, rule.id, target.id, ranges, "retained");
  }
  for (const rule of sourceRules) {
    budget.charge("maxCellReads", 1);
    if (!occupied.has(rule.id)) throw new TypeError("Moved rule is absent from the occupied identity catalog.");
    if ("scope" in rule && rule.scope) {emit(rule, rule.id, source.id, rule.ranges, "retained"); continue;}
    const moved = getCopiedRuleRanges(rule.ranges, source, target, bounds, start, budget);
    let retained = getRemainingRuleRanges(rule.ranges, source, bounds, budget);
    if (sameSheet) retained = getRemainingRuleRanges(retained, target, overwritten, budget);
    emit(rule, rule.id, source.id, retained, "retained");
    let id = rule.id;
    if (moved.length && retained.length && !sameSheet) {
      if (!Number.isSafeInteger(nextRule + 1)) throw new RangeError("Move rule identity space exhausted.");
      id = `rule-${nextRule}`;
      if (occupied.has(id)) throw new TypeError("Move rule allocator collides with an existing owner.");
      occupied.add(id); nextRule++;
    }
    emit(rule, id, target.id, moved, "moved");
  }
  return ownData({placements, nextRule});
}
