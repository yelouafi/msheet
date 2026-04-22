import { describe, expect, it } from "vitest";
import { canonicalizeFormulaInput } from "../../input";

describe("canonicalizeFormulaInput", () => {
  it("canonicalizes localized French function names via locale bundles", () => {
    expect(canonicalizeFormulaInput("=SOMME(A1;B1)", { decimalSeparator: "," })).toBe("=SUM(A1,B1)");
  });

  it("canonicalizes English parse aliases via locale bundles", () => {
    expect(canonicalizeFormulaInput("=AVG(A1,B1)")).toBe("=AVERAGE(A1,B1)");
  });
});
