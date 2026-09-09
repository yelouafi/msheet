import type {CellCoord, ConditionalFormatCondition} from "@msheet/core/types";
import type {RectBounds} from "@msheet/core/bounds";
import {rewriteConditionalFormatConditionFormulas} from "@msheet/core/conditional-format-formulas";
import type {AuthoredConditionalFormatRule} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {detachData} from "../internal/detach-data";
import {equalData} from "../internal/equal-data";
import {getCopiedRuleRanges, getRemainingRuleRanges} from "./range-transfer-coverage";
import {createRuleFormulaSlots} from "./create-rule-formula-slots";
import {copyRuleFormulaBindings} from "./copy-rule-formula-bindings";
import {rehostRuleFormulaBindings} from "./rehost-rule-formula-bindings";
import {restrictRuleFormulaBindings} from "./restrict-rule-formula-bindings";
type Sheet = {readonly id: string; readonly name: string; readonly rows: number; readonly cols: number};
export function conditionalFormatFormulaBasis(rule: Immutable<AuthoredConditionalFormatRule>, budget: CalculationBudget) {
  const formulas: string[] = [];
  rewriteConditionalFormatConditionFormulas(detachData<ConditionalFormatCondition>(rule.condition), formula => {
    budget.charge("maxExpressionSteps", formula.length + 1); formulas.push(formula); return formula;
  });
  const first = rule.ranges[0];
  const anchor = rule.formulaAnchor ?? (formulas.length && first
    ? {row: Math.min(first.start.row, first.end.row), col: Math.min(first.start.col, first.end.col)} : undefined);
  return {formulas, anchor};
}
/** Copy one range-owned rule, preserving one statistical population and its
 * priority/style. Labels remain shared until the enclosing copy/paste population
 * is assembled. Pivot-scoped rules travel with the Pivot participant. */
export function copyConditionalFormatRule(rule: Immutable<AuthoredConditionalFormatRule>, id: string, source: Sheet, destination: Sheet,
  bounds: Immutable<RectBounds>, start: Readonly<CellCoord>, budget: CalculationBudget, deferProjection = false): Immutable<AuthoredConditionalFormatRule> | null {
  if (rule.scope) return null;
  if (!id.trim() || id === rule.id || !source.id || !source.name || !destination.id || !destination.name) throw new TypeError("Invalid copied conditional-format identity.");
  const ranges = getCopiedRuleRanges(rule.ranges, source, destination, bounds, start, budget);
  if (!ranges.length) return null;
  const {formulas, anchor} = conditionalFormatFormulaBasis(rule, budget);
  const slots = rule.formulaBindings ?? (anchor ? createRuleFormulaSlots(formulas, rule.ranges, anchor, source, budget) : undefined);
  let formulaBindings = slots && copyRuleFormulaBindings(slots, source, destination, bounds, start, budget);
  if (formulaBindings && (source.id !== destination.id || source.name !== destination.name)) formulaBindings = rehostRuleFormulaBindings(formulaBindings, source, destination, budget);
  budget.charge("maxMaterializedCells", 1);
  const copiedAnchor = anchor && anchor.row >= bounds.topLeft.row && anchor.row <= bounds.bottomRight.row
    && anchor.col >= bounds.topLeft.col && anchor.col <= bounds.bottomRight.col
    ? {row: start.row + anchor.row - bounds.topLeft.row, col: start.col + anchor.col - bounds.topLeft.col} : ranges[0].start;
  return ownData({...rule, id, ranges, ...(anchor ? {formulaAnchor: formulaBindings?.length && !deferProjection ? copiedAnchor : anchor} : {}),
    ...(formulaBindings ? {formulaBindings} : {})});
}
export function retainConditionalFormatRuleOutside(rule: Immutable<AuthoredConditionalFormatRule>, sheet: Sheet,
  overwritten: Immutable<RectBounds>, budget: CalculationBudget): Immutable<AuthoredConditionalFormatRule> | null {
  if (rule.scope) return rule;
  const ranges = getRemainingRuleRanges(rule.ranges, sheet, overwritten, budget);
  if (!ranges.length) return null;
  if (equalData(ranges, rule.ranges)) return rule;
  const {anchor} = conditionalFormatFormulaBasis(rule, budget);
  const formulaBindings = rule.formulaBindings && restrictRuleFormulaBindings(rule.formulaBindings, ranges, budget);
  budget.charge("maxMaterializedCells", 1);
  return ownData({...rule, ranges, ...(anchor ? {formulaAnchor: anchor} : {}), ...(formulaBindings ? {formulaBindings} : {})});
}
