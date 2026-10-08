import {normalizeBounds} from "@msheet/core/bounds";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {projectBoundConditionalFormatRule} from "./project-bound-conditional-format-rule";
import {projectCopiedValidationRule} from "./project-copied-validation-rule";
import type {CellRange} from "@msheet/core/types";
import {ownData, type Immutable} from "../internal/owned-data";
import {equalData} from "../internal/equal-data";
import {unionRuleRanges} from "../internal/row-range-permutation";
import type {CalculationBudget} from "../model/calculation-limits";
import type {AuthoredConditionalFormatRule, AuthoredDataValidationRule} from "../model/workbook";
import type {RuleFormulaBindingSlot, StructuralFormulaBinding} from "../model/rule-formula-binding";
import {copyValidationRule, retainValidationRuleOutside} from "./copy-validation-rule";
import {copyConditionalFormatRule, retainConditionalFormatRuleOutside} from "./copy-conditional-format-rule";
import type {PasteSpecialTransfer} from "./paste-special-transfers";
type Rule = Immutable<AuthoredDataValidationRule> | Immutable<AuthoredConditionalFormatRule>;
type Sheet = {readonly id: string; readonly name: string; readonly rows: number; readonly cols: number};

/** Copy a single rule family with one new owner per captured identity. The
 * accumulated population and formula slots are finalized once, after all tiles. */
export function preparePasteSpecialRules(family: "validation" | "formats", originals: readonly Rule[], destination: Sheet,
  transfers: readonly PasteSpecialTransfer[], nextRule: number, occupiedIds: Iterable<string>, budget: CalculationBudget,
  registry?: FormulaFunctionRegistryReadView) {
  if (!Number.isSafeInteger(nextRule) || nextRule < 1) throw new TypeError("Invalid Paste Special rule cursor.");
  const occupied = new Set<string>();
  for (const id of occupiedIds) {budget.charge("maxMaterializedCells", 1); occupied.add(id);}
  const allocate = () => {
    while (occupied.has(`rule-${nextRule}`)) {
      budget.charge("maxExpressionSteps", 1);
      if (!Number.isSafeInteger(nextRule + 1)) throw new RangeError("Paste Special rule identity space exhausted.");
      nextRule++;
    }
    if (!Number.isSafeInteger(nextRule + 1)) throw new RangeError("Paste Special rule identity space exhausted.");
    const id = `rule-${nextRule++}`;
    budget.charge("maxMaterializedCells", 1); occupied.add(id); return id;
  };
  const coverage: CellRange[] = [];
  for (const transfer of transfers) {
    budget.charge("maxMaterializedCells", 1);
    coverage.push({start: {...transfer.targetStart}, end: {row: transfer.targetStart.row + transfer.range.end.row - transfer.range.start.row,
      col: transfer.targetStart.col + transfer.range.end.col - transfer.range.start.col}});
  }
  const targets = unionRuleRanges(coverage, budget);
  const result: Rule[] = [];
  for (const original of originals) {
    let retained: Rule | null = original;
    for (const target of targets) {
      if (!retained) break;
      budget.charge("maxExpressionSteps", 1);
      retained = family === "validation" ? retainValidationRuleOutside(retained as Immutable<AuthoredDataValidationRule>, destination, normalizeBounds(target), budget)
        : retainConditionalFormatRuleOutside(retained as Immutable<AuthoredConditionalFormatRule>, destination, normalizeBounds(target), budget);
    }
    if (retained) {budget.charge("maxMaterializedCells", 1); result.push(retained);}
  }
  const groups = new Map<string, {rule: Rule; ranges: CellRange[]; slots: Map<string, Immutable<StructuralFormulaBinding>[]>}>();
  const definitions = new Map<string, Omit<Rule, "id" | "ranges" | "formulaBindings">>();
  const ids = new Map<string, string>();
  for (const transfer of transfers) {
    const source = {...transfer.source.sheet, rows: transfer.source.sheet.gridRows, cols: transfer.source.sheet.gridCols};
    const sourceRules = family === "validation" ? source.dataValidationRules ?? [] : source.conditionalFormats ?? [];
    for (const rule of sourceRules) {
      budget.charge("maxExpressionSteps", 1);
      const {id: _id, ranges: _ranges, formulaBindings: _bindings, ...definition} = rule;
      const previousDefinition = definitions.get(rule.id);
      if (previousDefinition && !equalData(previousDefinition, definition)) throw new TypeError("Copied regions disagree about a shared rule definition.");
      if (!previousDefinition) {budget.charge("maxMaterializedCells", 1); definitions.set(rule.id, definition);}
      let id = ids.get(rule.id);
      if (!id) {id = allocate(); ids.set(rule.id, id);}
      const copied = family === "validation" ? copyValidationRule(rule as Immutable<AuthoredDataValidationRule>, id, source, destination, normalizeBounds(transfer.range), transfer.targetStart, budget)
        : copyConditionalFormatRule(rule as Immutable<AuthoredConditionalFormatRule>, id, source, destination, normalizeBounds(transfer.range), transfer.targetStart, budget);
      if (!copied) continue;
      let group = groups.get(rule.id);
      if (!group) {budget.charge("maxMaterializedCells", 1); group = {rule: copied, ranges: [], slots: new Map()}; groups.set(rule.id, group);}
      for (const range of copied.ranges) {budget.charge("maxMaterializedCells", 1); group.ranges.push(range);}
      for (const slot of copied.formulaBindings ?? []) {
        let bindings = group.slots.get(slot.formula);
        if (!bindings) {budget.charge("maxMaterializedCells", 1); bindings = []; group.slots.set(slot.formula, bindings);}
        for (const binding of slot.bindings) {budget.charge("maxMaterializedCells", 1); bindings.push(binding);}
      }
    }
  }
  for (const group of groups.values()) {
    const formulaBindings: RuleFormulaBindingSlot[] = [];
    for (const [formula, bindings] of group.slots) {budget.charge("maxMaterializedCells", 1); formulaBindings.push({formula, bindings});}
    budget.charge("maxMaterializedCells", 1);
    const assembled = ownData({...group.rule, ranges: unionRuleRanges(group.ranges, budget), ...(formulaBindings.length ? {formulaBindings} : {})});
    result.push(family === "validation" ? projectCopiedValidationRule(assembled as Immutable<AuthoredDataValidationRule>, budget, registry) : assembled);
  }
  return {rules: ownData(family === "formats" ? result.map(rule =>
    projectBoundConditionalFormatRule(rule as Immutable<AuthoredConditionalFormatRule>, budget, registry)) : result), nextRule};
}
