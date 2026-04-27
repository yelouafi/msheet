import { describe, expect, it } from "vitest";
import { getFormulaSignatureHelp } from "../../signature-help";

describe("getFormulaSignatureHelp", () => {
  it("returns the active function after an opening parenthesis", () => {
    expect(getFormulaSignatureHelp("=SUM(", 5)).toMatchObject({
      functionId: "sum",
      argumentIndex: 0,
      activeParameterIndex: 0,
      signature: {
        displayName: "SUM",
      },
    });
  });

  it("tracks the active argument as commas are typed", () => {
    expect(getFormulaSignatureHelp("=SUM(A1,", 8)).toMatchObject({
      functionId: "sum",
      argumentIndex: 1,
      activeParameterIndex: 1,
    });
  });

  it("returns the innermost active function in nested calls", () => {
    expect(getFormulaSignatureHelp("=IF(SUM(A1,", 11)).toMatchObject({
      functionId: "sum",
      argumentIndex: 1,
      activeParameterIndex: 1,
    });

    expect(getFormulaSignatureHelp("=IF(SUM(A1),", 12)).toMatchObject({
      functionId: "if",
      argumentIndex: 1,
      activeParameterIndex: 1,
    });
  });

  it("supports localized names and localized separators", () => {
    expect(getFormulaSignatureHelp("=SOMME.SI(A1:A3;", 16, {
      locale: "fr-FR",
      decimalSeparator: ",",
    })).toMatchObject({
      functionId: "sumif",
      argumentIndex: 1,
      activeParameterIndex: 1,
      signature: {
        displayName: "SOMME.SI",
        parameters: [
          { label: "plage" },
          { label: "critere" },
          { label: "somme_plage" },
        ],
      },
    });
  });

  it("can localize signatures independently from spreadsheet locale", () => {
    expect(getFormulaSignatureHelp("=SUM(A1;", 8, {
      locale: "fr-FR",
      functionLanguage: "en",
      decimalSeparator: ",",
    })).toMatchObject({
      functionId: "sum",
      argumentIndex: 1,
      activeParameterIndex: 1,
      signature: {
        displayName: "SUM",
        parameters: [
          { label: "number1" },
          { label: "number2" },
        ],
      },
    });
  });

  it("maps repeatable argument pairs back onto the repeating signature block", () => {
    expect(getFormulaSignatureHelp('=SUMIFS(A1,B1,"x",C1,', 21)).toMatchObject({
      functionId: "sumifs",
      argumentIndex: 4,
      activeParameterIndex: 4,
    });

    expect(getFormulaSignatureHelp('=SUMIFS(A1,B1,"x",C1,"y",D1,', 28)).toMatchObject({
      functionId: "sumifs",
      argumentIndex: 6,
      activeParameterIndex: 4,
    });
  });

  it("surfaces synthesized signatures for fixed-arity functions", () => {
    expect(getFormulaSignatureHelp("=ROUND(1,", 9)).toMatchObject({
      functionId: "round",
      argumentIndex: 1,
      activeParameterIndex: 1,
      signature: {
        displayName: "ROUND",
        parameters: [
          { label: "number" },
          { label: "num_digits" },
        ],
      },
    });
  });

  it("keeps showing the enclosing function when the cursor is at the end of the call", () => {
    expect(getFormulaSignatureHelp("=SUM(A1)", 8)).toMatchObject({
      functionId: "sum",
      argumentIndex: 0,
      activeParameterIndex: 0,
    });
  });

  it("returns null after the cursor moves past the function call", () => {
    expect(getFormulaSignatureHelp("=SUM(A1)+1", 10)).toBeNull();
  });
});
