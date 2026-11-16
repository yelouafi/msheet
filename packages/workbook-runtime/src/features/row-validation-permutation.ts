import {validationFormulaBasis} from "./validation-formula-basis";
import { prepareRowRuleFormulaPermutation } from "./row-rule-formula-permutation";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {projectValidationFormulaLabels} from "./project-validation-formula-labels";
import type { RectBounds } from "@msheet/core/bounds";
import type { AuthoredDataValidationRule as DataValidationRule } from "../model/workbook";
import { prepareRowDestinations } from "../internal/row-permutation";
import { prepareRowRangeGroups, unionRuleRanges } from "../internal/row-range-permutation";
import { detachData } from "../internal/detach-data";
import { equalData } from "../internal/equal-data";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Unbound rules keep their historical coordinate basis. Bound rules expose
 * the current anchor's template while retaining each cell's program.
 * No rule splitting or ID allocation is necessary. */
export function prepareRowValidationPermutation(current: readonly Immutable<DataValidationRule>[], bounds: Immutable<RectBounds>,
  sourceRows: readonly number[], budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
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
    const basis = validationFormulaBasis(condition);
    let formulaAnchor = basis.anchor;
    // Preserve the original implicit basis before moving the first range.
    if (basis.needsImplicitAnchor) {
      const first = rule.ranges[0];
      formulaAnchor = {row: Math.min(first.start.row, first.end.row), col: Math.min(first.start.col, first.end.col)};
      condition = basis.rebuild(undefined, formulaAnchor);
    }
    if (formulaBindings?.length && basis.anchored) {
      const anchor = formulaAnchor;
      budget.charge("maxCellReads", ranges.length);
      const covered = anchor && ranges.some(range => anchor.row >= range.start.row && anchor.row <= range.end.row
        && anchor.col >= range.start.col && anchor.col <= range.end.col);
      return ownData({...rule, ranges, ...projectValidationFormulaLabels(condition, formulaBindings, covered ? anchor : ranges[0].start, budget, registry)});
    }
    return ownData({...rule, ranges, ...(formulaBindings === undefined ? {} : {formulaBindings}), condition});
  });
  return equalData(rules, current) ? current : ownData(rules);
}
