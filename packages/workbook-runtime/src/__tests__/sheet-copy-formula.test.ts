import { expect, it } from "vitest";
import { rewriteSheetCopyFormula } from "../features/sheet-copy-formula";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

it("rewrites copied owner names without changing local references or cascading table substitutions", () => {
  const names = {sheets: [{from: "Source", to: "Source (2)"}], tables: [{from: "Sales", to: "Sales_2"}, {from: "Sales_2", to: "Sales_3"}]};
  const formula = '=Source!$A$1+A2+SUM(Sales[Amount],Sales_2[Amount])+"Source!A1"';
  expect(rewriteSheetCopyFormula(formula, names, createCalculationBudget(resolveCalculationLimits())))
    .toBe('=\'Source (2)\'!$A$1+A2+SUM(Sales_2[Amount],Sales_3[Amount])+"Source!A1"');
  expect(names.tables[0].to).toBe("Sales_2");
});

it("rejects an exhausted rewrite budget before producing expanded formula text", () => {
  const names = {sheets: [{from: "S", to: "Copy with a long quoted name"}], tables: []};
  expect(() => rewriteSheetCopyFormula("=S!A1", names,
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 100})))).toThrow("maxExpressionSteps");
  expect(rewriteSheetCopyFormula("=S!A1", names, createCalculationBudget(resolveCalculationLimits())))
    .toBe("='Copy with a long quoted name'!A1");
});
