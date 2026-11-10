import {canCollapseRuleFormulaBindings} from "./canonical-rule-formula-bindings";
import { normalizeBounds } from "@msheet/core/bounds";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {projectValidationFormulaLabels} from "./project-validation-formula-labels";
import type { AuthoredDataValidationRule } from "../model/workbook";
import type { CellShift } from "../internal/cell-shift";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { collectRuleFormulas } from "./document-rule-formula-slots";
import {validateCellShiftRectangularReference} from "./cell-shift-rectangular-reference";
import { prepareCellShiftRuleBindings } from "./cell-shift-rule-bindings";

/** List references follow their source sheet; coverage follows the rule host.
 * Removed sources remain broken even if later edits reuse their coordinates. */
export function prepareCellShiftValidationRules(current: readonly Immutable<AuthoredDataValidationRule>[] | undefined,
  host: {readonly id: string; readonly name: string}, target: {readonly id: string; readonly name: string},
  shift: CellShift, budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  if (!current) return current;
  const result: Immutable<AuthoredDataValidationRule>[] = [];
  for (const rule of current) {
    budget.charge("maxCellReads", 1);
    let condition = rule.condition;
    const formulas = collectRuleFormulas({family: "validation", value: condition}, budget);
    const anchor = (condition.kind === "number" || condition.kind === "customFormula" ? condition.formulaAnchor : undefined)
      ?? normalizeBounds(rule.ranges[0]).topLeft;
    const {ranges, slots} = prepareCellShiftRuleBindings(rule, formulas, anchor, host, target, shift, budget, registry);
    if (!ranges.length) continue;
    if (condition.kind === "list" && condition.source.kind === "range" && condition.source.sheetId === target.id && !condition.source.broken) {
      const source = condition.source;
      validateCellShiftRectangularReference(source.range, shift);
      const range = shift.mapRange(source.range);
      condition = ownData({...condition, source: range ? {...source, range} : {...source, broken: {code: "deletedRange" as const}}});
    }
    budget.charge("maxMaterializedCells", 1);
    if (slots.length && (condition.kind === "number" || condition.kind === "customFormula")) {
      const projected = host.id === target.id ? shift.mapCoordinate(anchor) : anchor;
      budget.charge("maxCellReads", ranges.length);
      const covered = projected && ranges.some(range => projected.row >= range.start.row && projected.row <= range.end.row
        && projected.col >= range.start.col && projected.col <= range.end.col);
      const formulaAnchor = covered ? projected : ranges[0].start;
      const labels = projectValidationFormulaLabels(condition, slots, formulaAnchor, budget, registry);
      const next = {...rule, ranges, ...labels};
      if (canCollapseRuleFormulaBindings(labels.formulaBindings, host, formulaAnchor, budget)) {
        const {formulaBindings: _bindings, ...collapsed} = next;
        result.push(ownData(collapsed));
      } else result.push(ownData(next));
    } else result.push(ownData({...rule, condition, ranges, ...(slots.length ? {formulaBindings: slots} : {})}));
  }
  return ownData(result);
}
