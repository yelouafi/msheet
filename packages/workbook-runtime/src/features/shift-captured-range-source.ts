import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {normalizeBounds} from "@msheet/core/bounds";
import {readRangeCopySource, readRangeCopySourceOrigin, registerRangeCopySource, type WorkbookRangeCopySource} from "../range-copy-source";
import type {CalculationBudget} from "../model/calculation-limits";
import type {CellShift} from "../internal/cell-shift";
import {ownData} from "../internal/owned-data";
import {prepareCellShiftCellReferences} from "./cell-shift-cell-references";
import {shiftCapturedFormulaBindingReferences} from "./cell-shift-formula-bindings";
import {createRuleFormulaSlots} from "./create-rule-formula-slots";
import {conditionalFormatFormulaBasis} from "./copy-conditional-format-rule";
import {anchoredValidationCondition} from "./copy-validation-rule";
import {collectRuleFormulas} from "./document-rule-formula-slots";
import {validateCellShiftRectangularReference} from "./cell-shift-rectangular-reference";

/** Rewrite detached references before relative placement; retain captured cells,
 * coverage, formula history and source identity throughout the private edit. */
export function shiftCapturedRangeSource(token: WorkbookRangeCopySource, target: {readonly id: string; readonly name: string},
  shift: CellShift, budget: CalculationBudget, registry: FormulaFunctionRegistryReadView) {
  const capture = readRangeCopySource(token), sheet = capture.sheet;
  const cells = prepareCellShiftCellReferences(sheet.cells, sheet.name, target, shift, budget).cells;
  const conditionalFormats = sheet.conditionalFormats?.map(rule => {
    budget.charge("maxMaterializedCells", 1);
    if (rule.scope || rule.pivotFormulas) throw new TypeError("Captured cell ranges cannot own Pivot-scoped formula programs.");
    const {formulas, anchor} = conditionalFormatFormulaBasis(rule, budget);
    const slots = rule.formulaBindings ?? (anchor ? createRuleFormulaSlots(formulas, rule.ranges, anchor, sheet, budget) : undefined);
    return {...rule, ...(slots ? {formulaBindings: slots.map(slot => ({...slot,
      bindings: shiftCapturedFormulaBindingReferences(slot.bindings, target, shift, budget, registry, sheet)}))} : {})};
  });
  const dataValidationRules = sheet.dataValidationRules?.map(rule => {
    budget.charge("maxMaterializedCells", 1);
    let condition = anchoredValidationCondition(rule);
    const formulas = collectRuleFormulas({family: "validation", value: condition}, budget);
    const anchor = ((condition.kind === "customFormula" || condition.kind === "number") && condition.formulaAnchor)
      || normalizeBounds(rule.ranges[0]).topLeft;
    const slots = rule.formulaBindings ?? createRuleFormulaSlots(formulas, rule.ranges, anchor, sheet, budget);
    if (condition.kind === "list" && condition.source.kind === "range" && condition.source.sheetId === target.id && !condition.source.broken) {
      const source = condition.source;
      validateCellShiftRectangularReference(source.range, shift);
      const range = shift.mapRange(source.range);
      condition = ownData({...condition, source: range ? {...source, range} : {...source, broken: {code: "deletedRange" as const}}});
    }
    return {...rule, condition, ...(slots ? {formulaBindings: slots.map(slot => ({...slot,
      bindings: shiftCapturedFormulaBindingReferences(slot.bindings, target, shift, budget, registry, sheet)}))} : {})};
  });
  return registerRangeCopySource(ownData({...capture, sheet: {...sheet, cells,
    ...(conditionalFormats ? {conditionalFormats} : {}), ...(dataValidationRules ? {dataValidationRules} : {})}}), readRangeCopySourceOrigin(token));
}
