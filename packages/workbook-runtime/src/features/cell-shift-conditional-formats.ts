import type { AuthoredConditionalFormatRule, AuthoredPivot } from "../model/workbook";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { projectPivotRuleFormulaLabels } from "./project-pivot-rule-formula-labels";
import type { CellShift } from "../internal/cell-shift";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { collectRuleFormulas } from "./document-rule-formula-slots";
import { prepareCellShiftOrdinaryConditionalFormat } from "./cell-shift-ordinary-conditional-format";
import { projectCellShiftPivotFormulaCoordinate } from "./cell-shift-pivot-formula-coordinate";
import { updatePivotRuleFormulas } from "./update-pivot-rule-formulas";
import { transformPivotRuleFormulas } from "./transform-pivot-rule-formulas";
import { getPivotThresholdFormulaPlacement } from "./pivot-formula-program";
type Pivots = Readonly<Record<string, Immutable<Pick<AuthoredPivot, "sheetId" | "anchor">>>>;

/** Generated coverage follows retained report membership. Root supplies both
 * report placements after proving complete output ownership for the shift. */
export function prepareCellShiftConditionalFormats(current: readonly Immutable<AuthoredConditionalFormatRule>[] | undefined,
  host: {readonly id: string; readonly name: string}, target: {readonly id: string; readonly name: string},
  shift: CellShift, previousPivots: Pivots, nextPivots: Pivots, budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  if (!current) return current;
  const result: Immutable<AuthoredConditionalFormatRule>[] = [];
  for (const rule of current) {
    budget.charge("maxCellReads", 1);
    if (!rule.scope) {
      const next = prepareCellShiftOrdinaryConditionalFormat(rule, host, target, shift, budget, registry);
      if (next) {budget.charge("maxMaterializedCells", 1); result.push(next);}
      continue;
    }
    if (rule.formulaBindings) throw new TypeError("Scoped Pivot rules cannot use ordinary formula bindings.");
    const pivot = previousPivots[rule.scope.pivotTableId], nextPivot = nextPivots[rule.scope.pivotTableId];
    if (!pivot || !nextPivot || pivot.sheetId !== host.id || nextPivot.sheetId !== host.id)
      throw new TypeError("Cell shift Pivot conditional-format owners are not settled.");
    const formulas = collectRuleFormulas({family: "conditionalFormat", value: rule.condition}, budget);
    budget.charge("maxMaterializedCells", 1);
    if (formulas.length) {
      const anchor = rule.formulaAnchor ?? rule.ranges[0]?.start ?? pivot.anchor;
      const previous = {scope: rule.scope, sheetId: host.id, sheetName: host.name, anchor: pivot.anchor};
      const next = {...previous, anchor: nextPivot.anchor};
      const initial = rule.pivotFormulas ?? updatePivotRuleFormulas(undefined,
        {definition: {scope: rule.scope, condition: rule.condition, formulaAnchor: anchor}, placement: previous}, budget);
      const pivotFormulas = transformPivotRuleFormulas(initial, rule.condition, previous, next, {kind: "cellShift", target, shift}, budget);
      const formulaAnchor = getPivotThresholdFormulaPlacement(pivotFormulas.slots[0].program, budget).cell;
      result.push(ownData({...rule, ranges: [], formulaAnchor,
        ...projectPivotRuleFormulaLabels(rule.condition, pivotFormulas, budget, registry)}));
    } else {
      const formulaAnchor = rule.formulaAnchor && host.id === target.id
        ? projectCellShiftPivotFormulaCoordinate(rule.formulaAnchor, shift, true) : rule.formulaAnchor;
      result.push(ownData({...rule, ranges: [], ...(formulaAnchor ? {formulaAnchor} : {})}));
    }
  }
  return ownData(result);
}
