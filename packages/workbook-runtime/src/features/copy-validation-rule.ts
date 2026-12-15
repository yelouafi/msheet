import {validationFormulaBasis} from "./validation-formula-basis";
import type {CellCoord} from "@msheet/core/types";
import type {RectBounds} from "@msheet/core/bounds";
import type {AuthoredDataValidationRule} from "../model/workbook";
import type {RuleFormulaBindingSlot} from "../model/rule-formula-binding";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {equalData} from "../internal/equal-data";
import {getCopiedRuleRanges, getRemainingRuleRanges} from "./range-transfer-coverage";
import {copyRuleFormulaBindings} from "./copy-rule-formula-bindings";
import {rehostRuleFormulaBindings} from "./rehost-rule-formula-bindings";
import {restrictRuleFormulaBindings} from "./restrict-rule-formula-bindings";
import {anchoredValidationCondition, resolveCopyRuleFormulaBindings} from "./resolve-copy-rule-formula-bindings";
type Sheet = {readonly id: string; readonly name: string; readonly rows: number; readonly cols: number};

/** One logical copied rule with a caller-allocated fresh ID. List source ranges
 * remain explicit source references; messages and checkbox presentation travel. */
export function copyValidationRule(rule: Immutable<AuthoredDataValidationRule>, id: string, source: Sheet, destination: Sheet,
  bounds: Immutable<RectBounds>, start: Readonly<CellCoord>, budget: CalculationBudget, deferProjection = false): Immutable<AuthoredDataValidationRule> | null {
  if (!id.trim() || id === rule.id || !source.id || !source.name || !destination.id || !destination.name) throw new TypeError("Invalid copied validation identity.");
  const ranges = getCopiedRuleRanges(rule.ranges, source, destination, bounds, start, budget);
  if (!ranges.length) return null;
  let condition = anchoredValidationCondition(rule);
  const {slots} = resolveCopyRuleFormulaBindings({family: "validation", rule}, source, budget);
  let formulaBindings: readonly Immutable<RuleFormulaBindingSlot>[] | undefined;
  if (slots) {
    formulaBindings = copyRuleFormulaBindings(slots, source, destination, bounds, start, budget);
    if ((source.id !== destination.id || source.name !== destination.name)) formulaBindings = rehostRuleFormulaBindings(formulaBindings, source, destination, budget);
  }
  budget.charge("maxMaterializedCells", 1);
  const basis = validationFormulaBasis(condition);
  if (formulaBindings?.length && !deferProjection && basis.anchored) {
    const anchor = basis.anchor;
    const formulaAnchor = anchor && anchor.row >= bounds.topLeft.row && anchor.row <= bounds.bottomRight.row
      && anchor.col >= bounds.topLeft.col && anchor.col <= bounds.bottomRight.col
      ? {row: start.row + anchor.row - bounds.topLeft.row, col: start.col + anchor.col - bounds.topLeft.col} : ranges[0].start;
    condition = basis.rebuild(undefined, formulaAnchor);
  }
  return ownData({...rule, id, ranges, condition, ...(formulaBindings ? {formulaBindings} : {})});
}

/** Retain one destination rule's original basis when removing overwritten cells. */
export function retainValidationRuleOutside(rule: Immutable<AuthoredDataValidationRule>, sheet: Sheet,
  overwritten: Immutable<RectBounds>, budget: CalculationBudget): Immutable<AuthoredDataValidationRule> | null {
  const ranges = getRemainingRuleRanges(rule.ranges, sheet, overwritten, budget);
  if (!ranges.length) return null;
  if (equalData(ranges, rule.ranges)) return rule;
  const formulaBindings = rule.formulaBindings && restrictRuleFormulaBindings(rule.formulaBindings, ranges, budget);
  budget.charge("maxMaterializedCells", 1);
  return ownData({...rule, ranges, condition: anchoredValidationCondition(rule), ...(formulaBindings ? {formulaBindings} : {})});
}
