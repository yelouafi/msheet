import {validationFormulaBasis} from "./validation-formula-basis";
import {projectCopiedValidationRule} from "./project-copied-validation-rule";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {groupFilledFormulaRule} from "./fill-formula-rule-groups";
import {restrictRuleFormulaBindings} from "./restrict-rule-formula-bindings";
import {projectConditionalFormatFormulaLabels} from "./project-conditional-format-formula-labels";
import type {RectBounds} from "@msheet/core/bounds";
import type {AuthoredConditionalFormatRule, AuthoredDataValidationRule} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import type {FillRangeGeometry} from "./fill-range-geometry";
import {fillRuleCoverage} from "./fill-rule-coverage";
import {fillRuleFormulaBindings} from "./fill-rule-formula-bindings";
import {retainValidationRuleOutside} from "./copy-validation-rule";
import {retainConditionalFormatRuleOutside} from "./copy-conditional-format-rule";
import {anchoredValidationCondition, conditionalFormatFormulaBasis} from "./resolve-copy-rule-formula-bindings";
import {collectRuleFormulas} from "./document-rule-formula-slots";
import {createRuleFormulaSlots} from "./create-rule-formula-slots";

type Sheet = {readonly id: string; readonly name: string; readonly rows: number; readonly cols: number;
  readonly dataValidationRules?: readonly Immutable<AuthoredDataValidationRule>[];
  readonly conditionalFormats?: readonly Immutable<AuthoredConditionalFormatRule>[]};
/** Statistical rules retain one new owner and one population across
 * filled ranges. Existing owners keep their identities outside successful targets. */
export function fillRangeRules(sheet: Sheet, geometry: Immutable<FillRangeGeometry>, targets: readonly Immutable<RectBounds>[],
  nextRule: number, occupiedIds: Iterable<string>, budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  if (!Number.isSafeInteger(nextRule) || nextRule < 1) throw new TypeError("Invalid fill rule cursor.");
  const occupied = new Set<string>();
  for (const id of occupiedIds) {
    budget.charge("maxExpressionSteps", 1); budget.charge("maxMaterializedCells", 1);
    if (!id) throw new TypeError("Invalid occupied rule identity.");
    occupied.add(id);
  }
  const allocate = (sourceId: string) => {
    if (!occupied.has(sourceId)) throw new TypeError("Filled rule is absent from the occupied identity catalog.");
    if (!Number.isSafeInteger(nextRule + 1)) throw new RangeError("Fill rule identity space exhausted.");
    const id = `rule-${nextRule}`;
    if (occupied.has(id)) throw new TypeError("Fill rule allocator collides with an existing owner.");
    nextRule++; return id;
  };
  function retained<T>(rules: readonly T[], retain: (rule: T, target: Immutable<RectBounds>) => T | null) {
    const result: T[] = [];
    for (const original of rules) {
      budget.charge("maxExpressionSteps", 1);
      let rule: T | null = original;
      for (const target of targets) {
        if (rule === null) break;
        budget.charge("maxExpressionSteps", 1); rule = retain(rule, target);
      }
      if (rule !== null) {budget.charge("maxMaterializedCells", 1); result.push(rule);}
    }
    return result;
  }
  const dataValidationRules = retained(sheet.dataValidationRules ?? [], (rule, target) => retainValidationRuleOutside(rule, sheet, target, budget));
  const conditionalFormats = retained(sheet.conditionalFormats ?? [], (rule, target) => retainConditionalFormatRuleOutside(rule, sheet, target, budget));
  for (const rule of sheet.dataValidationRules ?? []) {
    const ranges = fillRuleCoverage(rule.ranges, geometry, targets, budget);
    if (!ranges.length) continue;
    const id = allocate(rule.id), condition = anchoredValidationCondition(rule);
    let slots = rule.formulaBindings;
    if (!slots) {
      const formulas = collectRuleFormulas({family: "validation", value: condition}, budget);
      if (formulas.length) {
        const basis = validationFormulaBasis(condition);
        const anchor = basis.anchored ? basis.anchor! : rule.ranges[0].start;
        slots = createRuleFormulaSlots(formulas, rule.ranges, anchor, sheet, budget);
      }
    }
    const formulaBindings = slots && fillRuleFormulaBindings(slots, geometry, targets, budget);
    budget.charge("maxMaterializedCells", 1);
    dataValidationRules.push(projectCopiedValidationRule(ownData({...rule, id, ranges, condition, ...(formulaBindings ? {formulaBindings} : {})}), budget, registry));
  }
  for (const rule of sheet.conditionalFormats ?? []) {
    if (rule.scope) continue;
    const ranges = fillRuleCoverage(rule.ranges, geometry, targets, budget);
    if (!ranges.length) continue;
    const {formulas, anchor} = conditionalFormatFormulaBasis(rule, budget);
    const slots = rule.formulaBindings ?? (anchor ? createRuleFormulaSlots(formulas, rule.ranges, anchor, sheet, budget) : undefined);
    const formulaBindings = slots && fillRuleFormulaBindings(slots, geometry, targets, budget);
    if (rule.condition.type === "formula" && formulaBindings?.length === 1) {
      const groups = groupFilledFormulaRule(formulaBindings[0], budget, registry);
      if (groups.length > 1) {
        for (const group of groups) {
          const slots = restrictRuleFormulaBindings(formulaBindings, group.ranges, budget);
          const formulaAnchor = group.ranges[0].start;
          const labels = projectConditionalFormatFormulaLabels(rule.condition, slots, formulaAnchor, budget, registry);
          budget.charge("maxMaterializedCells", 1);
          conditionalFormats.push(ownData({...rule, id: allocate(rule.id), ranges: group.ranges, formulaAnchor, ...labels}));
        }
        continue;
      }
    }
    const id = allocate(rule.id);
    budget.charge("maxMaterializedCells", 1);
    conditionalFormats.push(ownData({...rule, id, ranges, ...(anchor ? {formulaAnchor: anchor} : {}), ...(formulaBindings ? {formulaBindings} : {})}));
  }
  return ownData({dataValidationRules, conditionalFormats, nextRule});
}
