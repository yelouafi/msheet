import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import type {RectBounds} from "@msheet/core/bounds";
import type {AuthoredSheet} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {getCopiedRuleRanges} from "./range-transfer-coverage";
import {restrictRuleFormulaBindings} from "./restrict-rule-formula-bindings";
import {anchoredValidationCondition} from "./copy-validation-rule";
import {conditionalFormatFormulaBasis} from "./copy-conditional-format-rule";

/** Capture selected rule coverage without rebasing its original formula program. */
export function captureRangeRules(sheet: Immutable<AuthoredSheet>, bounds: Immutable<RectBounds>, budget: CalculationBudget) {
  const grid = {rows: MAX_ROWS, cols: MAX_COLS};
  const dataValidationRules = (sheet.dataValidationRules ?? []).flatMap(rule => {
    budget.charge("maxCellReads", 1);
    const ranges = getCopiedRuleRanges(rule.ranges, grid, grid, bounds, bounds.topLeft, budget);
    if (!ranges.length) return [];
    const formulaBindings = rule.formulaBindings && restrictRuleFormulaBindings(rule.formulaBindings, ranges, budget);
    budget.charge("maxMaterializedCells", 1);
    return [ownData({...rule, ranges, condition: anchoredValidationCondition(rule), ...(formulaBindings ? {formulaBindings} : {})})];
  });
  const conditionalFormats = (sheet.conditionalFormats ?? []).flatMap(rule => {
    budget.charge("maxCellReads", 1);
    if (rule.scope) return [];
    const ranges = getCopiedRuleRanges(rule.ranges, grid, grid, bounds, bounds.topLeft, budget);
    if (!ranges.length) return [];
    const {anchor} = conditionalFormatFormulaBasis(rule, budget);
    const formulaBindings = rule.formulaBindings && restrictRuleFormulaBindings(rule.formulaBindings, ranges, budget);
    budget.charge("maxMaterializedCells", 1);
    return [ownData({...rule, ranges, ...(anchor ? {formulaAnchor: anchor} : {}), ...(formulaBindings ? {formulaBindings} : {})})];
  });
  return ownData({dataValidationRules, conditionalFormats});
}
