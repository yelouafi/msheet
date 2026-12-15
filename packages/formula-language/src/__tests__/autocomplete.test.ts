import { describe, expect, it } from "vitest";
import { TEST_DOUBLEUP_FUNCTION_REGISTRY } from "./helpers/custom-function-pack";
import {
  applyFormulaAutocompleteSuggestion,
  getFormulaAutocomplete,
} from "../autocomplete";

describe("getFormulaAutocomplete", () => {
  it.each([
    ['=IF("a""SUM",1,2)', 11],
    ['=IF("a""SUM', 11],
    ['=IF("a\\SUM",1,2)', 10],
    ['=IF("a\\SUM', 10],
    ['="a""b\\SUM"', 10],
    ['="a""b\\SUM', 10],
  ])("does not offer completions inside Excel string literals: %s at %i", (input, cursor) => {
    expect(getFormulaAutocomplete(input, cursor)).toBeNull();
  });

  it.each([
    ['="a""b"SUM', 7, 10],
    ['="a\\"SUM', 5, 8],
    ['="a""b\\"SUM', 8, 11],
  ])("offers completions immediately after the closing quote: %s", (input, start, end) => {
    const result = getFormulaAutocomplete(input, end, {limit: 1});
    expect(result).toEqual({
      query: "SUM", replaceStart: start, replaceEnd: end,
      suggestions: [{key: "function:sum", kind: "function", label: "SUM", detail: "number1, [number2], ..."}],
    });
  });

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

  it("returns table name suggestions", () => {
    const result = getFormulaAutocomplete("=sal", 4, {
      tables: {
        table_1: {
          id: "table_1",
          name: "SalesData",
          sheetId: "sheet_1",
          range: {
            start: { row: 0, col: 0 },
            end: { row: 2, col: 2 },
          },
          hasHeaders: true,
          columns: [
            { id: "column_1", name: "Product", index: 0 },
            { id: "column_2", name: "Qty", index: 1 },
          ],
        },
      },
      sheetNames: { sheet_1: "Input" },
    });

    expect(result?.suggestions).toContainEqual({
      key: "table:SALESDATA",
      kind: "table",
      label: "SalesData",
      detail: "Input!A1:C3",
    });
  });

  it("ranks workbook names and tables before functions for matching prefixes", () => {
    const result = getFormulaAutocomplete("=su", 3, {
      namedRanges: {
        SUPPLIES: {
          name: "Supplies",
          sheetId: "sheet_1",
          start: { row: 0, col: 0 },
          end: { row: 0, col: 0 },
        },
      },
      tables: {
        table_1: {
          id: "table_1",
          name: "Summary",
          sheetId: "sheet_1",
          range: {
            start: { row: 0, col: 2 },
            end: { row: 2, col: 3 },
          },
          hasHeaders: true,
          columns: [
            { id: "column_1", name: "Label", index: 0 },
            { id: "column_2", name: "Value", index: 1 },
          ],
        },
      },
    });

    expect(result?.suggestions.slice(0, 2).map((suggestion) => suggestion.kind).sort()).toEqual([
      "name",
      "table",
    ]);
    expect(result?.suggestions.findIndex((suggestion) => suggestion.label === "SUM"))
      .toBeGreaterThan(1);
  });

  it("ranks structured reference columns before other suggestions", () => {
    const result = getFormulaAutocomplete("=[@s", 4, {
      currentSheetId: "sheet_1",
      currentCell: { row: 1, col: 2 },
      tables: {
        table_1: {
          id: "table_1",
          name: "SalesData",
          sheetId: "sheet_1",
          range: {
            start: { row: 0, col: 0 },
            end: { row: 2, col: 2 },
          },
          hasHeaders: true,
          columns: [
            { id: "column_1", name: "SKU", index: 0 },
            { id: "column_2", name: "Subtotal", index: 1 },
          ],
        },
      },
    });

    expect(result?.suggestions.map((suggestion) => suggestion.kind)).toEqual([
      "tableColumn",
      "tableColumn",
    ]);
    expect(result?.suggestions[0]).toMatchObject({
      label: "SKU",
      detail: "",
      insertText: "[@SKU]",
    });
  });

  it("returns current-row structured column suggestions inside a table", () => {
    const result = getFormulaAutocomplete("=[@", 3, {
      currentSheetId: "sheet_1",
      currentCell: { row: 1, col: 2 },
      tables: {
        table_1: {
          id: "table_1",
          name: "SalesData",
          sheetId: "sheet_1",
          range: {
            start: { row: 0, col: 0 },
            end: { row: 2, col: 2 },
          },
          hasHeaders: true,
          columns: [
            { id: "column_1", name: "Product", index: 0 },
            { id: "column_2", name: "Qty", index: 1 },
            { id: "column_3", name: "Sales Amount", index: 2 },
          ],
        },
      },
    });

    expect(result).toMatchObject({
      query: "",
      replaceStart: 1,
      replaceEnd: 3,
    });
    expect(result?.suggestions).toContainEqual(expect.objectContaining({
      key: "table-column:table_1:column_2:currentRow",
      kind: "tableColumn",
      label: "Qty",
      detail: "",
      insertText: "[@Qty]",
    }));
    expect(result?.suggestions).toContainEqual(expect.objectContaining({
      label: "Sales Amount",
      insertText: "[@[Sales Amount]]",
    }));
  });

  it("returns explicit table column suggestions after a table bracket", () => {
    const result = getFormulaAutocomplete("=SalesData[q", 12, {
      tables: {
        table_1: {
          id: "table_1",
          name: "SalesData",
          sheetId: "sheet_1",
          range: {
            start: { row: 0, col: 0 },
            end: { row: 2, col: 2 },
          },
          hasHeaders: true,
          columns: [
            { id: "column_1", name: "Product", index: 0 },
            { id: "column_2", name: "Qty", index: 1 },
          ],
        },
      },
    });

    expect(result).toMatchObject({
      query: "q",
      replaceStart: 1,
      replaceEnd: 12,
    });
    expect(result?.suggestions).toEqual([
      expect.objectContaining({
        key: "table-column:table_1:column_2:tableColumn",
        kind: "tableColumn",
        label: "Qty",
        detail: "",
        insertText: "SalesData[Qty]",
      }),
    ]);
  });

  it("returns structured reference parts after an explicit table bracket", () => {
    const result = getFormulaAutocomplete("=SalesData[", 11, {
      tables: {
        table_1: {
          id: "table_1",
          name: "SalesData",
          sheetId: "sheet_1",
          range: {
            start: { row: 0, col: 0 },
            end: { row: 2, col: 2 },
          },
          hasHeaders: true,
          columns: [
            { id: "column_1", name: "Product", index: 0 },
            { id: "column_2", name: "Qty", index: 1 },
          ],
        },
      },
    });

    expect(result).toMatchObject({
      query: "",
      replaceStart: 1,
      replaceEnd: 11,
    });
    expect(result?.suggestions.map((suggestion) => suggestion.label)).toEqual([
      "@ - This Row",
      "Product",
      "Qty",
      "#All",
      "#Data",
      "#Headers",
      "#Totals",
    ]);
    expect(result?.suggestions).toContainEqual(expect.objectContaining({
      key: "structured-reference:table_1:this-row",
      kind: "structuredReference",
      label: "@ - This Row",
      detail: "",
      insertText: "SalesData[@",
      continueAutocomplete: true,
    }));
    expect(result?.suggestions).toContainEqual(expect.objectContaining({
      key: "structured-reference:table_1:data",
      kind: "structuredReference",
      label: "#Data",
      insertText: "SalesData[#Data]",
    }));
  });

  it("returns explicit current-row table column suggestions after table at-sign", () => {
    const result = getFormulaAutocomplete("=SalesData[@", 12, {
      tables: {
        table_1: {
          id: "table_1",
          name: "SalesData",
          sheetId: "sheet_1",
          range: {
            start: { row: 0, col: 0 },
            end: { row: 2, col: 2 },
          },
          hasHeaders: true,
          columns: [
            { id: "column_1", name: "Product", index: 0 },
            { id: "column_2", name: "Qty", index: 1 },
            { id: "column_3", name: "Sales Amount", index: 2 },
          ],
        },
      },
    });

    expect(result).toMatchObject({
      query: "",
      replaceStart: 1,
      replaceEnd: 12,
    });
    expect(result?.suggestions.map((suggestion) => suggestion.label)).toEqual([
      "Product",
      "Qty",
      "Sales Amount",
    ]);
    expect(result?.suggestions).toContainEqual(expect.objectContaining({
      key: "table-column:table_1:column_2:explicitCurrentRow",
      kind: "tableColumn",
      label: "Qty",
      detail: "",
      insertText: "SalesData[@Qty]",
    }));
    expect(result?.suggestions).toContainEqual(expect.objectContaining({
      label: "Sales Amount",
      insertText: "SalesData[@[Sales Amount]]",
    }));
  });

  it("does not return current-row structured suggestions outside a table", () => {
    expect(getFormulaAutocomplete("=[@", 3, {
      currentSheetId: "sheet_1",
      currentCell: { row: 10, col: 0 },
      tables: {
        table_1: {
          id: "table_1",
          name: "SalesData",
          sheetId: "sheet_1",
          range: {
            start: { row: 0, col: 0 },
            end: { row: 2, col: 2 },
          },
          hasHeaders: true,
          columns: [
            { id: "column_1", name: "Product", index: 0 },
            { id: "column_2", name: "Qty", index: 1 },
          ],
        },
      },
    })).toBeNull();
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

  it("replaces partial structured refs with selected table columns", () => {
    const result = getFormulaAutocomplete("=[@q", 4, {
      currentSheetId: "sheet_1",
      currentCell: { row: 1, col: 2 },
      tables: {
        table_1: {
          id: "table_1",
          name: "SalesData",
          sheetId: "sheet_1",
          range: {
            start: { row: 0, col: 0 },
            end: { row: 2, col: 2 },
          },
          hasHeaders: true,
          columns: [
            { id: "column_1", name: "Product", index: 0 },
            { id: "column_2", name: "Qty", index: 1 },
          ],
        },
      },
    });
    expect(result).not.toBeNull();
    if (!result) {
      throw new Error("Expected autocomplete suggestions");
    }

    const applied = applyFormulaAutocompleteSuggestion(
      "=[@q",
      result.suggestions[0]!,
      result,
    );

    expect(applied).toEqual({
      value: "=[@Qty]",
      cursor: 7,
    });
  });

  it("applies the table current-row structured reference step", () => {
    const tables = {
      table_1: {
        id: "table_1",
        name: "SalesData",
        sheetId: "sheet_1",
        range: {
          start: { row: 0, col: 0 },
          end: { row: 2, col: 2 },
        },
        hasHeaders: true,
        columns: [
          { id: "column_1", name: "Product", index: 0 },
          { id: "column_2", name: "Qty", index: 1 },
        ],
      },
    };
    const result = getFormulaAutocomplete("=SalesData[", 11, { tables });
    expect(result).not.toBeNull();
    if (!result) {
      throw new Error("Expected autocomplete suggestions");
    }

    const thisRowSuggestion = result.suggestions.find((suggestion) =>
      suggestion.label === "@ - This Row"
    );
    expect(thisRowSuggestion).toBeTruthy();
    const applied = applyFormulaAutocompleteSuggestion(
      "=SalesData[",
      thisRowSuggestion!,
      result,
    );

    expect(applied).toEqual({
      value: "=SalesData[@",
      cursor: 12,
    });

    const nextResult = getFormulaAutocomplete(applied.value, applied.cursor, { tables });
    expect(nextResult?.suggestions).toContainEqual(expect.objectContaining({
      label: "Qty",
      insertText: "SalesData[@Qty]",
    }));
  });

  it("replaces explicit current-row structured refs with selected table columns", () => {
    const result = getFormulaAutocomplete("=SalesData[@q", 13, {
      tables: {
        table_1: {
          id: "table_1",
          name: "SalesData",
          sheetId: "sheet_1",
          range: {
            start: { row: 0, col: 0 },
            end: { row: 2, col: 2 },
          },
          hasHeaders: true,
          columns: [
            { id: "column_1", name: "Product", index: 0 },
            { id: "column_2", name: "Qty", index: 1 },
          ],
        },
      },
    });
    expect(result).not.toBeNull();
    if (!result) {
      throw new Error("Expected autocomplete suggestions");
    }

    const applied = applyFormulaAutocompleteSuggestion(
      "=SalesData[@q",
      result.suggestions[0]!,
      result,
    );

    expect(applied).toEqual({
      value: "=SalesData[@Qty]",
      cursor: 16,
    });
  });
});
