import { prepareRowRuleFormulaPermutation } from "./row-rule-formula-permutation";
import type { RectBounds } from "@msheet/core/bounds";
import type { AuthoredDataValidationRule as DataValidationRule } from "../model/workbook";
import { prepareRowDestinations } from "../internal/row-permutation";
import { prepareRowRangeGroups, unionRuleRanges } from "../internal/row-range-permutation";
import { detachData } from "../internal/detach-data";
import { equalData } from "../internal/equal-data";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Move coverage while retaining the formula coordinate basis. Translating both
 * formula and anchor is redundant and can irreversibly introduce #REF!.
 * No rule splitting or ID allocation is necessary. */
export function prepareRowValidationPermutation(current: readonly Immutable<DataValidationRule>[], bounds: Immutable<RectBounds>,
  sourceRows: readonly number[], budget: CalculationBudget) {
  const destinations = prepareRowDestinations(bounds, sourceRows, budget);
  const ids = new Set<string>();
  for (const rule of current) {
    budget.charge("maxCellReads", 1);
    if (!rule.id || ids.has(rule.id) || !rule.ranges.length) throw new TypeError("Invalid validation rule identity or ranges.");
    ids.add(rule.id);
  }
  if (sourceRows.every((row, index) => row === bounds.topLeft.row + index)) return current;
  const rules = current.map(rule => {
    const groups = prepareRowRangeGroups(rule.ranges, bounds, destinations, budget);
    const ranges = unionRuleRanges(groups.flatMap(group => detachData(group.ranges)), budget);
    if (equalData(ranges, rule.ranges) && !rule.formulaBindings) return rule;
    const formulaBindings = rule.formulaBindings === undefined ? undefined
      : prepareRowRuleFormulaPermutation(rule.formulaBindings, bounds, destinations, budget);
    let condition = rule.condition;
    // Preserve the original implicit basis before moving the first range.
    if (condition.kind === "number" && !condition.formulaAnchor
      && (condition.operand.kind === "formula" || condition.operand2?.kind === "formula")) {
      const first = rule.ranges[0];
      condition = {...condition, formulaAnchor: {row: Math.min(first.start.row, first.end.row), col: Math.min(first.start.col, first.end.col)}};
    }
    return ownData({...rule, ranges, ...(formulaBindings === undefined ? {} : {formulaBindings}), condition});
  });
  return equalData(rules, current) ? current : ownData(rules);
}
