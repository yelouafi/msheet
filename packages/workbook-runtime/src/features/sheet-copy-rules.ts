import { rewriteConditionalFormatConditionFormulas } from "@msheet/core/conditional-format-formulas";
import type { ConditionalFormatCondition, ConditionalFormatPivotScope } from "@msheet/core/types";
import { detachData } from "../internal/detach-data";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { AuthoredConditionalFormatRule, AuthoredDataValidationRule } from "../model/workbook";
import type { RuleFormulaBindingSlot } from "../model/rule-formula-binding";
import { copySheetFormulaBindings, validateSheetCopyBindingOwners, type SheetCopyBindingOwners } from "./sheet-copy-bindings";
import { copySheetPivotFormulaProgram } from "./sheet-copy-pivot-formula";
import { rewriteSheetCopyFormula } from "./sheet-copy-formula";

function preparation(id: string, previousId: string, owners: SheetCopyBindingOwners, budget: CalculationBudget) {
  validateSheetCopyBindingOwners(owners, budget);
  if (!id || id === previousId) throw new TypeError("Invalid copied rule identity.");
  budget.charge("maxMaterializedCells", 1);
  return {
    formula: (formula: string) => rewriteSheetCopyFormula(formula,
      {sheets: [{from: owners.source.name, to: owners.target.name}], tables: owners.tables}, budget),
    slots: (slots: readonly Immutable<RuleFormulaBindingSlot>[]) => slots.map(slot => {
      budget.charge("maxMaterializedCells", 1);
      // Labels select the historical program; they are not current formula text.
      return {formula: slot.formula, bindings: copySheetFormulaBindings(slot.bindings, owners, budget)};
    }),
  };
}

export function copySheetValidationRule(rule: Immutable<AuthoredDataValidationRule>, id: string,
  owners: SheetCopyBindingOwners, budget: CalculationBudget): Immutable<AuthoredDataValidationRule> {
  const rewrite = preparation(id, rule.id, owners, budget);
  let condition = rule.condition;
  if (condition.kind === "list" && condition.source.kind === "range" && condition.source.sheetId === owners.source.id)
    condition = {...condition, source: {...condition.source, sheetId: owners.target.id}};
  if (!rule.formulaBindings) {
    if (condition.kind === "customFormula") condition = {...condition, formula: rewrite.formula(condition.formula)};
    else if (condition.kind === "number") condition = {...condition,
      operand: condition.operand.kind === "formula" ? {...condition.operand, formula: rewrite.formula(condition.operand.formula)} : condition.operand,
      ...(condition.operand2?.kind === "formula" ? {operand2: {...condition.operand2, formula: rewrite.formula(condition.operand2.formula)}} : {})};
  }
  return ownData({...rule, id, condition,
    ...(rule.formulaBindings ? {formulaBindings: rewrite.slots(rule.formulaBindings)} : {})});
}

export function copySheetConditionalFormatRule(rule: Immutable<AuthoredConditionalFormatRule>, id: string,
  owners: SheetCopyBindingOwners, budget: CalculationBudget): Immutable<AuthoredConditionalFormatRule> {
  const rewrite = preparation(id, rule.id, owners, budget);
  const scope = (value: Immutable<ConditionalFormatPivotScope>) => {
    if (!Object.hasOwn(owners.pivotIds, value.pivotTableId)) throw new TypeError("Missing copied rule Pivot owner.");
    return {...value, pivotTableId: owners.pivotIds[value.pivotTableId]!};
  };
  budget.charge("maxMaterializedCells", rule.ranges.length);
  return ownData({...rule, id, ranges: rule.ranges.map(range => range.sheet?.toUpperCase() === owners.source.name.toUpperCase()
    ? {...range, sheet: owners.target.name} : range),
    condition: rule.formulaBindings || rule.pivotFormulas ? rule.condition
      : rewriteConditionalFormatConditionFormulas(detachData<ConditionalFormatCondition>(rule.condition), rewrite.formula),
    ...(rule.scope ? {scope: scope(rule.scope)} : {}),
    ...(rule.formulaBindings ? {formulaBindings: rewrite.slots(rule.formulaBindings)} : {}),
    ...(rule.pivotFormulas ? {pivotFormulas: {scope: scope(rule.pivotFormulas.scope), slots: rule.pivotFormulas.slots.map(slot => {
      budget.charge("maxMaterializedCells", 1);
      return {...slot, program: copySheetPivotFormulaProgram(slot.program, owners, budget)};
    })}} : {}),
  });
}
