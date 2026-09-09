import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {AuthoredConditionalFormatRule} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {projectConditionalFormatFormulaLabels} from "./project-conditional-format-formula-labels";

/** Finalize an assembled range-owned population. Copy tiles retain shared slot
 * identities until this point; projecting each tile earlier would split them. */
export function projectBoundConditionalFormatRule(rule: Immutable<AuthoredConditionalFormatRule>, budget: CalculationBudget,
  registry?: FormulaFunctionRegistryReadView): Immutable<AuthoredConditionalFormatRule> {
  if (rule.scope || !rule.formulaBindings?.length) return rule;
  const preferred = rule.formulaAnchor;
  budget.charge("maxCellReads", rule.ranges.length);
  const covered = preferred && rule.ranges.some(range => preferred.row >= range.start.row && preferred.row <= range.end.row
    && preferred.col >= range.start.col && preferred.col <= range.end.col);
  const formulaAnchor = covered ? preferred : rule.ranges[0]?.start;
  if (!formulaAnchor) throw new TypeError("Bound conditional-format rule has no coverage.");
  return ownData({...rule, formulaAnchor,
    ...projectConditionalFormatFormulaLabels(rule.condition, rule.formulaBindings, formulaAnchor, budget, registry)});
}
