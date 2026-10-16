import {isCellCoordinate} from "@msheet/core/cell-address";
import { prepareRowRuleFormulaPermutation } from "./row-rule-formula-permutation";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { projectConditionalFormatFormulaLabels } from "./project-conditional-format-formula-labels";
import type { RectBounds } from "@msheet/core/bounds";
import type { ConditionalFormatCondition } from "@msheet/core/types";
import type { AuthoredConditionalFormatRule as ConditionalFormatRule } from "../model/workbook";
import { rewriteConditionalFormatConditionFormulas } from "@msheet/core/conditional-format-formulas";
import { prepareRowDestinations } from "../internal/row-permutation";
import { prepareRowRangeGroups, unionRuleRanges } from "../internal/row-range-permutation";
import { detachData } from "../internal/detach-data";
import { equalData } from "../internal/equal-data";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Coverage and formula basis have distinct ownership. Preserve one rule's
 * priority, stop behavior and statistical population instead of splitting it
 * into independent rules for each row displacement. */
export function prepareRowConditionalFormatPermutation(current: readonly Immutable<ConditionalFormatRule>[], bounds: Immutable<RectBounds>,
  sourceRows: readonly number[], budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  const destinations = prepareRowDestinations(bounds, sourceRows, budget);
  const ids = new Set<string>();
  for (const rule of current) {
    budget.charge("maxCellReads", 1);
    if (!rule.id || ids.has(rule.id) || (!rule.ranges.length && !rule.scope)) throw new TypeError("Invalid conditional-format identity or ranges.");
    if (rule.formulaAnchor && !isCellCoordinate(rule.formulaAnchor.row as number, rule.formulaAnchor.col as number))
      throw new TypeError("Invalid conditional-format anchor.");
    ids.add(rule.id);
  }
  if (sourceRows.every((row, index) => row === bounds.topLeft.row + index)) return current;
  const rules = current.map(rule => {
    // A Pivot-scoped rule owns a semantic target, not the materialized coverage.
    // Its coverage is rederived with the Pivot; sorting must not relocate it.
    if (rule.scope) return rule;
    if (rule.ranges.some(range => range.sheet !== undefined)) throw new TypeError("Conditional-format coverage must be local to its owning sheet.");
    const groups = prepareRowRangeGroups(rule.ranges, bounds, destinations, budget);
    const ranges = unionRuleRanges(groups.flatMap(group => detachData(group.ranges)), budget);
    if (equalData(ranges, rule.ranges) && !rule.formulaBindings) return rule;
    const formulaBindings = rule.formulaBindings === undefined ? undefined
      : prepareRowRuleFormulaPermutation(rule.formulaBindings, bounds, destinations, budget);
    let hasFormula = false;
    rewriteConditionalFormatConditionFormulas(detachData<ConditionalFormatCondition>(rule.condition), formula => {
      budget.charge("maxDependencyEdges", 1);
      hasFormula = true;
      return formula;
    });
    const first = rule.ranges[0];
    let formulaAnchor = rule.formulaAnchor ?? (hasFormula
      ? {row: Math.min(first.start.row, first.end.row), col: Math.min(first.start.col, first.end.col)} : undefined);
    if (formulaBindings && formulaAnchor) {
      budget.charge("maxCellReads", ranges.length);
      if (!ranges.some(range => formulaAnchor!.row >= range.start.row && formulaAnchor!.row <= range.end.row
        && formulaAnchor!.col >= range.start.col && formulaAnchor!.col <= range.end.col)) formulaAnchor = {...ranges[0].start};
    }
    return ownData({...rule, ranges, ...(formulaBindings && formulaAnchor
      ? projectConditionalFormatFormulaLabels(rule.condition, formulaBindings, formulaAnchor, budget, registry)
      : formulaBindings === undefined ? {} : {formulaBindings}), ...(formulaAnchor ? {formulaAnchor} : {})});
  });
  return equalData(rules, current) ? current : ownData(rules);
}
