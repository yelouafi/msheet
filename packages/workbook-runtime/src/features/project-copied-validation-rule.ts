import {validationFormulaBasis} from "./validation-formula-basis";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {AuthoredDataValidationRule} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {projectValidationFormulaLabels} from "./project-validation-formula-labels";

/** Project only after all copied pieces share their final slot identities.
 * Retained destination rules keep their original coordinate basis. */
export function projectCopiedValidationRule(rule: Immutable<AuthoredDataValidationRule>, budget: CalculationBudget,
  registry?: FormulaFunctionRegistryReadView): Immutable<AuthoredDataValidationRule> {
  const condition = rule.condition, basis = validationFormulaBasis(condition);
  if (!rule.formulaBindings?.length || !basis.anchored) return rule;
  const anchor = basis.anchor;
  budget.charge("maxCellReads", rule.ranges.length);
  const covered = anchor && rule.ranges.some(range => anchor.row >= range.start.row && anchor.row <= range.end.row
    && anchor.col >= range.start.col && anchor.col <= range.end.col);
  const formulaAnchor = covered ? anchor : rule.ranges[0]?.start;
  if (!formulaAnchor) throw new TypeError("Copied validation rule has no coverage.");
  return ownData({...rule, ...projectValidationFormulaLabels(condition, rule.formulaBindings, formulaAnchor, budget, registry)});
}
