import { normalizeBounds } from "@msheet/core/bounds";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { projectConditionalFormatFormulaLabels } from "./project-conditional-format-formula-labels";
import type { AuthoredConditionalFormatRule } from "../model/workbook";
import type { CellShift } from "../internal/cell-shift";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { collectRuleFormulas } from "./document-rule-formula-slots";
import { prepareCellShiftRuleBindings } from "./cell-shift-rule-bindings";

/** Ordinary worksheet coverage remains one statistical population. Scoped
 * Pivot rules require semantic membership and their separate formula programs. */
export function prepareCellShiftOrdinaryConditionalFormat(rule: Immutable<AuthoredConditionalFormatRule>,
  host: {readonly id: string; readonly name: string}, target: {readonly id: string; readonly name: string},
  shift: CellShift, budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  if (rule.scope) throw new TypeError("Scoped Pivot rules require cell shift semantic projection.");
  const anchor = rule.formulaAnchor ?? normalizeBounds(rule.ranges[0]).topLeft;
  const formulas = collectRuleFormulas({family: "conditionalFormat", value: rule.condition}, budget);
  const {ranges, slots} = prepareCellShiftRuleBindings(rule, formulas, anchor, host, target, shift, budget);
  if (!ranges.length) return null;
  const projected = slots.length && host.id === target.id ? shift.mapCoordinate(anchor) : anchor;
  const covered = projected && ranges.some(range => {
    budget.charge("maxCellReads", 1);
    return projected.row >= range.start.row && projected.row <= range.end.row
      && projected.col >= range.start.col && projected.col <= range.end.col;
  });
  budget.charge("maxMaterializedCells", 1);
  const formulaAnchor = covered ? projected! : ranges[0].start;
  return ownData({...rule, ranges, ...(slots.length ? {
    ...projectConditionalFormatFormulaLabels(rule.condition, slots, formulaAnchor, budget, registry), formulaAnchor} : {})});
}
