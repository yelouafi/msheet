import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {AuthoredConditionalFormatRule} from "../model/workbook";
import type {PivotFormulaProgram} from "../model/pivot-formula-program";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {decodeDocumentFormulaMove} from "./document-formula-move";
import {collectRuleFormulas} from "./document-rule-formula-slots";
import {updatePivotRuleFormulas} from "./update-pivot-rule-formulas";
import {transformPivotRuleFormulas} from "./transform-pivot-rule-formulas";
import {createPivotRuleFormulaReader} from "./pivot-rule-formula-reader";
import {projectPivotRuleFormulaLabels} from "./project-pivot-rule-formula-labels";

type Result = Pick<Parameters<typeof createPivotRuleFormulaReader>[0], "report" | "grid">;

/** Retain the semantic report/measure owner, including empty coverage. Range
 * movement changes references and editable templates, never report placement. Root
 * must supply every scoped rule, then settle coverage against the final result. */
export function movePivotConditionalFormatRule(rule: Immutable<AuthoredConditionalFormatRule>, result: Result,
  move: Extract<PivotFormulaProgram["transforms"][number], {kind: "move"}>, budget: CalculationBudget,
  registry?: FormulaFunctionRegistryReadView): Immutable<AuthoredConditionalFormatRule> {
  if (!rule.scope || rule.scope.pivotTableId !== result.report.id || rule.formulaBindings)
    throw new TypeError("Invalid Pivot conditional-format move owner.");
  const decodedMove = decodeDocumentFormulaMove(move, budget);
  if (decodedMove.relocate) throw new TypeError("A range move cannot relocate a Pivot formula caller.");
  const formulas = collectRuleFormulas({family: "conditionalFormat", value: rule.condition}, budget);
  const formulaAnchor = rule.formulaAnchor ?? rule.ranges[0]?.start ?? result.report.anchor;
  const owner = {scope: rule.scope, sheetId: result.report.sheetId, sheetName: result.report.sheetName, anchor: result.report.anchor};
  const initial = rule.pivotFormulas ?? updatePivotRuleFormulas(undefined,
    {definition: {scope: rule.scope, condition: rule.condition, formulaAnchor}, placement: owner}, budget);
  const pivotFormulas = transformPivotRuleFormulas(initial, rule.condition, owner, owner, {kind: "rangeMove", transform: {...decodedMove, relocate: false}}, budget);
  createPivotRuleFormulaReader({...result, scope: rule.scope, condition: rule.condition, formulas: pivotFormulas}, budget, registry).preflight();
  if (!formulas.length) return rule;
  budget.charge("maxMaterializedCells", 1);
  return ownData({...rule, formulaAnchor, ...projectPivotRuleFormulaLabels(rule.condition, pivotFormulas, budget, registry)});
}
