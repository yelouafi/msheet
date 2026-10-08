import { rewriteFormulaOwnerNames, type FormulaOwnerNameReplacements } from "@msheet/formula-language";
import type { CalculationBudget } from "../model/calculation-limits";

/** Canonical authored formula text only. Historical formula bindings are separate
 * owners and require their own copy transform before publication. */
export function rewriteSheetCopyFormula(formula: string, names: FormulaOwnerNameReplacements, budget: CalculationBudget): string {
  budget.charge("maxExpressionSteps", formula.length);
  let maximumReplacementLength = 1;
  for (const entries of [names.sheets, names.tables]) for (const entry of entries) {
    budget.charge("maxExpressionSteps", 1 + entry.from.length + entry.to.length);
    budget.charge("maxMaterializedCells", 1);
    maximumReplacementLength = Math.max(maximumReplacementLength, entry.to.length * 2 + 2);
  }
  // Token replacements cannot outnumber original characters. Reserve a conservative
  // bound before creating expanded quoted names or tokenizing the input.
  budget.charge("maxExpressionSteps", formula.length * maximumReplacementLength);
  return rewriteFormulaOwnerNames(formula, names);
}
