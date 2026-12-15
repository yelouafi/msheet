import { describe, expect, it } from "vitest";
import { TEST_DOUBLEUP_FUNCTION_REGISTRY } from "./helpers/custom-function-pack";
import {
  applyFormulaSignatureOption,
  getFormulaSignatureHelp,
  resolveFormulaSignatureOptionIndex,
} from "../signature-help";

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

  it("surfaces pack-owned signatures for fixed-arity functions", () => {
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

  it("maps repeatable math arguments onto the pack-owned repeating signature block", () => {
    expect(getFormulaSignatureHelp("=GCD(1,2,", 9)).toMatchObject({
      functionId: "gcd",
      argumentIndex: 2,
      activeParameterIndex: 1,
      signature: {
        displayName: "GCD",
        repeatableParameterStart: 1,
        parameters: [
          { label: "number1" },
          { label: "number2" },
        ],
      },
    });
  });

  it("returns argument bounds and enum options for the active parameter", () => {
    expect(getFormulaSignatureHelp("=SUBTOTAL(10,A1:A3)", 12)).toMatchObject({
      functionId: "subtotal",
      argumentIndex: 0,
      argumentStart: 10,
      argumentEnd: 12,
      signature: {
        parameters: expect.arrayContaining([
          expect.objectContaining({
            id: "function_num",
            options: expect.arrayContaining([
              expect.objectContaining({ value: "9", label: "SUM" }),
              expect.objectContaining({ value: "109", label: "SUM", annotation: "ignore_hidden_rows" }),
            ]),
          }),
        ]),
      },
    });
  });

  it("replaces the active argument when a signature option is applied", () => {
    const help = getFormulaSignatureHelp("=SUBTOTAL(10,A1:A3)", 12);
    expect(help).not.toBeNull();
    if (!help) {
      throw new Error("Expected SUBTOTAL signature help");
    }

    expect(applyFormulaSignatureOption("=SUBTOTAL(10,A1:A3)", help, "109")).toEqual({
      value: "=SUBTOTAL(109,A1:A3)",
      cursor: 13,
    });
  });

  it("matches the active option to the current argument value when possible", () => {
    const help = getFormulaSignatureHelp("=SUBTOTAL(109,A1:A3)", 13);
    expect(help).not.toBeNull();
    if (!help) {
      throw new Error("Expected SUBTOTAL signature help");
    }

    expect(resolveFormulaSignatureOptionIndex("=SUBTOTAL(109,A1:A3)", help)).toBe(19);
    expect(resolveFormulaSignatureOptionIndex("=SUBTOTAL(109,A1:A3)", help, 3)).toBe(3);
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

  it("supports localized custom function signatures from an injected registry", () => {
    expect(getFormulaSignatureHelp("=DOUBLEPLUS(", 12, {
      locale: "fr-FR",
      functionRegistry: TEST_DOUBLEUP_FUNCTION_REGISTRY,
    })).toMatchObject({
      functionId: "doubleup",
      argumentIndex: 0,
      activeParameterIndex: 0,
      signature: {
        displayName: "DOUBLEPLUS",
        parameters: [
          { label: "valeur" },
        ],
      },
    });
  });
});

it("keeps commas and calls inside doubled-quote strings out of signature help", () => {
  const input = '=IF("a"",SUM(\\b",1,2)';
  expect(getFormulaSignatureHelp(input, 14)).toMatchObject({functionId: "if", argumentIndex: 0});
  expect(getFormulaSignatureHelp(input, 17)).toMatchObject({functionId: "if", argumentIndex: 1});
});
