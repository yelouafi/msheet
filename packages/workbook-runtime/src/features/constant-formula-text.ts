import {getFormulaExpression} from "@msheet/formula-language";
import {tokenize} from "@msheet/formula/tokenizer";
import {TokenType} from "@msheet/formula/tokens";
import type {CalculationBudget} from "../model/calculation-limits";

/** Absolute A1 references remain absolute through every replay operation. Without
 * structured references, formula text cannot depend on the instance coordinate.
 * This proves text constancy, not constancy of the formula's calculated value. */
export function constantFormulaText(formula: string, budget: CalculationBudget) {
  budget.charge("maxExpressionSteps", formula.length + 1);
  const expression = getFormulaExpression(formula);
  if (expression === null) return false;
  try {
    return tokenize(expression, {decimalSeparator: "."}).every(token => token.type !== TokenType.StructuredReference
      && (token.type !== TokenType.CellRef || /^\$[A-Z]+\$[0-9]+$/i.test(token.value))
      && (token.type !== TokenType.ColumnRange || /^\$[A-Z]+:\$[A-Z]+$/i.test(token.value))
      && (token.type !== TokenType.RowRange || /^\$[0-9]+:\$[0-9]+$/.test(token.value)));
  } catch {return false;}
}

