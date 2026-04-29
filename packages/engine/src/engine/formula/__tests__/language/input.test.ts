import { describe, expect, it } from "vitest";
import { canonicalizeFormulaInput, localizeFormulaInput } from "../../input";

describe("canonicalizeFormulaInput", () => {
  it("canonicalizes localized French function names via locale bundles", () => {
    expect(canonicalizeFormulaInput("=SOMME(A1;B1)", { decimalSeparator: "," })).toBe("=SUM(A1,B1)");
  });

  it("canonicalizes English parse aliases via locale bundles", () => {
    expect(canonicalizeFormulaInput("=AVG(A1,B1)")).toBe("=AVERAGE(A1,B1)");
  });

  it("localizes canonical formulas for decimal-comma display", () => {
    expect(localizeFormulaInput("=SUM(A1,B1)", {
      locale: "fr-FR",
      decimalSeparator: ",",
    })).toBe("=SOMME(A1;B1)");
  });

  it("localizes canonical booleans and decimal literals", () => {
    expect(localizeFormulaInput("=IF(TRUE,1.5,FALSE)", {
      locale: "fr-FR",
      decimalSeparator: ",",
    })).toBe("=SI(VRAI;1,5;FAUX)");
  });

  it("can keep English function language with French separators", () => {
    expect(localizeFormulaInput("=SUM(TRUE,1.5,FALSE)", {
      locale: "fr-FR",
      functionLanguage: "en",
      decimalSeparator: ",",
    })).toBe("=SUM(TRUE;1,5;FALSE)");
  });
});
