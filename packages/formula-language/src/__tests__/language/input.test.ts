import { describe, expect, it } from "vitest";
import { TEST_DOUBLEUP_FUNCTION_REGISTRY } from "../helpers/custom-function-pack";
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

  it("canonicalizes and localizes array-pack function names", () => {
    expect(canonicalizeFormulaInput("=TRIER(PRENDRE(A1:B3;2);2;-1)", {
      decimalSeparator: ",",
    })).toBe("=SORT(TAKE(A1:B3,2),2,-1)");

    expect(localizeFormulaInput("=HSTACK(TOCOL(A1:B2),VSTACK(C1,C2))", {
      locale: "fr-FR",
      decimalSeparator: ",",
    })).toBe("=ASSEMB.H(DANSCOL(A1:B2);ASSEMB.V(C1;C2))");
  });

  it("canonicalizes custom localized function names through an injected registry", () => {
    expect(canonicalizeFormulaInput("=DOUBLEPLUS(A1)", {
      locale: "fr-FR",
      functionRegistry: TEST_DOUBLEUP_FUNCTION_REGISTRY,
    })).toBe("=DOUBLEUP(A1)");
  });

  it("localizes custom canonical function names through an injected registry", () => {
    expect(localizeFormulaInput("=DOUBLEUP(A1)", {
      locale: "fr-FR",
      functionRegistry: TEST_DOUBLEUP_FUNCTION_REGISTRY,
    })).toBe("=DOUBLEPLUS(A1)");
  });
});

it("round-trips doubled quotes and backslashes through French formula input", () => {
  const settings = {locale: "fr-FR", decimalSeparator: ","};
  const localized = localizeFormulaInput('=TEXT(1.5,"a""b")', settings);
  expect(localized).toBe('=TEXTE(1,5;"a""b")');
  expect(canonicalizeFormulaInput(localized, settings)).toBe('=TEXT(1.5,"a""b")');
  expect(localizeFormulaInput('=TEXT(1.5,"a""b\\c")+2.5', settings)).toBe('=TEXTE(1,5;"a""b\\c")+2,5');
  expect(canonicalizeFormulaInput('=TEXTE(1,5;"a""b\\c")+2,5', settings)).toBe('=TEXT(1.5,"a""b\\c")+2.5');
});
