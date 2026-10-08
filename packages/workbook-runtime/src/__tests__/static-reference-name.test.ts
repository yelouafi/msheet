import { expect, it } from "vitest";
import { isStaticReferenceName } from "../features/static-reference-name";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
it("recognizes only qualified absolute reference expressions", () => {
  for (const formula of ["=Sheet1!$A$1", "=Sheet1!$A$1:$B$2", "=('A B'!$A$1:$A$2,Sheet2!$C$4:$C$5)"])
    expect(isStaticReferenceName(formula, budget())).toBe(true);
  for (const formula of ["=$A$1", "=Sheet1!A1", "=SUM(Sheet1!$A$1)", "=1+2", "=#REF!", "=OtherName", "=", "=Sheet1!$A$1+0"])
    expect(isStaticReferenceName(formula, budget())).toBe(false);
  expect(() => isStaticReferenceName("=Sheet1!$A$1", budget({maxExpressionSteps: 1}))).toThrow("Calculation limit");
});
