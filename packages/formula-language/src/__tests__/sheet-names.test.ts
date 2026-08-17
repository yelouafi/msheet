import { describe, expect, it } from "vitest";
import {
  invalidateSheetRefsInFormula,
  renameNamedRangeRefsInFormula,
} from "../sheet-names";

describe("defined-name and sheet-name rewrites", () => {
  it("permanently invalidates references to a deleted worksheet", () => {
    expect(invalidateSheetRefsInFormula(
      "=Inputs!A1+SUM(Inputs!B2:C3)+Inputs!LocalRate+Other!A1",
      "Inputs",
    )).toBe("=#REF!+SUM(#REF!)+#REF!+Other!A1");
  });

  it("does not rewrite LAMBDA parameters or their bound references", () => {
    expect(renameNamedRangeRefsInFormula(
      "=LAMBDA(Rate,TaxRate,Rate+TaxRate+Sheet1!Rate)",
      "Rate",
      "RenamedRate",
    )).toBe("=LAMBDA(Rate,TaxRate,Rate+TaxRate+Sheet1!RenamedRate)");
  });

  it("lets callers select qualified references individually", () => {
    expect(renameNamedRangeRefsInFormula(
      "=Rate+Sheet1!Rate+WorkbookFile!Rate+Typo!Rate",
      "Rate",
      "TaxRate",
      {
        shouldRename: ({ qualifier }) => qualifier === "Sheet1" || qualifier === "WorkbookFile",
      },
    )).toBe("=Rate+Sheet1!TaxRate+WorkbookFile!TaxRate+Typo!Rate");
  });
});
