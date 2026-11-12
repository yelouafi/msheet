import type {CellCoord, ConditionalFormatCondition} from "@msheet/core/types";
import {rewriteConditionalFormatConditionFormulas} from "@msheet/core/conditional-format-formulas";
import {detachData} from "../internal/detach-data";
import type {Immutable} from "../internal/owned-data";
import type {AuthoredConditionalFormatRule, AuthoredDataValidationRule} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";
import {collectRuleFormulas} from "./document-rule-formula-slots";
import {createRuleFormulaSlots} from "./create-rule-formula-slots";

export function anchoredValidationCondition(rule: Immutable<AuthoredDataValidationRule>) {
  const condition = rule.condition;
  if (condition.kind !== "number" || condition.formulaAnchor || !(condition.operand.kind === "formula" || condition.operand2?.kind === "formula")) return condition;
  const first = rule.ranges[0];
  if (!first) throw new TypeError("Validation rule has no formula basis.");
  return {...condition, formulaAnchor: {row: Math.min(first.start.row, first.end.row), col: Math.min(first.start.col, first.end.col)}};
}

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
/** Ordinary copy and packed capture resolve exactly the same historical basis.
 * Condition text remains the slot key until paste projects its final labels. */
export function resolveCopyRuleFormulaBindings(input:
  {readonly family: "validation"; readonly rule: Immutable<AuthoredDataValidationRule>} |
  {readonly family: "conditionalFormat"; readonly rule: Immutable<AuthoredConditionalFormatRule>},
  source: {readonly id: string; readonly name: string}, budget: CalculationBudget) {
  let formulas: readonly string[], anchor: Readonly<CellCoord> | undefined;
  if (input.family === "validation") {
    const condition = anchoredValidationCondition(input.rule);
    formulas = input.rule.formulaBindings ? [] : collectRuleFormulas({family: "validation", value: condition}, budget);
    anchor = condition.kind === "customFormula" || condition.kind === "number" ? condition.formulaAnchor : input.rule.ranges[0]?.start;
  } else {
    ({formulas, anchor} = conditionalFormatFormulaBasis(input.rule, budget));
  }
  const slots = input.rule.formulaBindings ?? (anchor ? createRuleFormulaSlots(formulas, input.rule.ranges, anchor, source, budget) : undefined);
  return {anchor, slots};
}
