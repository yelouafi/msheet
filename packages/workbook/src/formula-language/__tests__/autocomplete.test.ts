import { describe, expect, it } from "vitest";
import { TEST_DOUBLEUP_FUNCTION_REGISTRY } from "../../formula/__tests__/helpers/custom-function-pack";
import {
  applyFormulaAutocompleteSuggestion,
  getFormulaAutocomplete,
} from "../autocomplete";

describe("getFormulaAutocomplete", () => {
  it("returns function suggestions for identifier prefixes", () => {
    const result = getFormulaAutocomplete("=su", 3);

    expect(result?.query).toBe("su");
    expect(result?.suggestions.some((suggestion) => suggestion.label === "SUM")).toBe(true);
  });

  it("returns localized function labels while matching canonical names", () => {
    const result = getFormulaAutocomplete("=su", 3, { locale: "fr-FR" });

    expect(result?.suggestions.some((suggestion) => suggestion.label === "SOMME")).toBe(true);
  });

  it("returns localized function parameter previews with the active argument separator", () => {
    const result = getFormulaAutocomplete("=so", 3, {
      locale: "fr-FR",
      decimalSeparator: ",",
    });

    expect(result?.suggestions).toContainEqual(expect.objectContaining({
      key: "function:sum",
      kind: "function",
      label: "SOMME",
      detail: "nombre1; [nombre2]; ...",
    }));
  });

  it("can show English function labels while keeping semicolon separators", () => {
    const result = getFormulaAutocomplete("=su", 3, {
      locale: "fr-FR",
      functionLanguage: "en",
      decimalSeparator: ",",
    });

    expect(result?.suggestions).toContainEqual(expect.objectContaining({
      key: "function:sum",
      kind: "function",
      label: "SUM",
      detail: "number1; [number2]; ...",
    }));
  });

  it("shows synthesized fixed-arity parameter previews", () => {
    const result = getFormulaAutocomplete("=ro", 3);

    expect(result?.suggestions).toContainEqual(expect.objectContaining({
      key: "function:round",
      kind: "function",
      label: "ROUND",
      detail: "number, [num_digits]",
    }));
  });

  it("prefers localized function matches over canonical fallback labels", () => {
    const result = getFormulaAutocomplete("=so", 3, { locale: "fr-FR" });

    expect(result?.suggestions[0]).toMatchObject({
      key: "function:sum",
      label: "SOMME",
    });
  });

  it("returns workbook name suggestions", () => {
    const result = getFormulaAutocomplete("=bud", 4, {
      namedRanges: {
        BUDGET: {
          name: "Budget",
          sheetId: "sheet_2",
          start: { row: 1, col: 1 },
          end: { row: 2, col: 2 },
        },
      },
      sheetNames: { sheet_2: "Input" },
    });

    expect(result?.suggestions).toContainEqual({
      key: "name:BUDGET",
      kind: "name",
      label: "Budget",
      detail: "Input!B2:C3",
    });
  });

  it("does not suggest completions for A1-style cell refs", () => {
    expect(getFormulaAutocomplete("=A1", 3)).toBeNull();
  });

  it("includes custom functions from an injected registry", () => {
    const result = getFormulaAutocomplete("=dou", 4, {
      functionRegistry: TEST_DOUBLEUP_FUNCTION_REGISTRY,
    });

    expect(result?.suggestions).toContainEqual(expect.objectContaining({
      key: "function:doubleup",
      label: "DOUBLEUP",
    }));
  });
});

describe("applyFormulaAutocompleteSuggestion", () => {
  it("inserts function suggestions with an opening parenthesis", () => {
    const result = getFormulaAutocomplete("=su", 3);
    expect(result).not.toBeNull();
    if (!result) {
      throw new Error("Expected autocomplete suggestions");
    }

    const applied = applyFormulaAutocompleteSuggestion(
      "=su",
      result.suggestions.find((suggestion) => suggestion.label === "SUM")!,
      result,
    );

    expect(applied).toEqual({
      value: "=SUM(",
      cursor: 5,
    });
  });

  it("replaces the current token with the selected workbook name", () => {
    const result = getFormulaAutocomplete("=bud+1", 4, {
      namedRanges: {
        BUDGET: {
          name: "Budget",
          sheetId: "sheet_1",
          start: { row: 0, col: 0 },
          end: { row: 0, col: 0 },
        },
      },
    });
    expect(result).not.toBeNull();
    if (!result) {
      throw new Error("Expected autocomplete suggestions");
    }

    const applied = applyFormulaAutocompleteSuggestion(
      "=bud+1",
      result.suggestions[0]!,
      result,
    );

    expect(applied).toEqual({
      value: "=Budget+1",
      cursor: 7,
    });
  });
});
