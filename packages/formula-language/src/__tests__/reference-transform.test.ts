import { describe, expect, it } from "vitest";
import { translateFormulaReferences } from "../reference-transform";

describe("translateFormulaReferences", () => {
  it("shifts relative cell references and preserves absolute anchors", () => {
    expect(translateFormulaReferences("=A1+$B$2+C$3+$D4", 2, 1)).toBe("=B3+$B$2+D$3+$D6");
  });

  it("shifts ranges and qualified references", () => {
    expect(translateFormulaReferences("=SUM(A1:B2,Sheet2!C3:D4)", 1, 2)).toBe(
      "=SUM(C2:D3,Sheet2!E4:F5)",
    );
  });

  it("turns references that move before row or column zero into #REF!", () => {
    expect(translateFormulaReferences("=A1+B2", -1, 0)).toBe("=#REF!+B1");
    expect(translateFormulaReferences("=A1:B2", 0, -1)).toBe("=#REF!");
  });
});
