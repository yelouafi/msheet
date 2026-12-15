import { describe, expect, it } from "vitest";
import {
  invalidateSheetRefsInFormula,
  renameSheetRefsInFormula,
  qualifyNamedRangeRefsInFormula,
  renameNamedRangeQualifierRefsInFormula,
  renameNamedRangeRefsInFormula,
} from "../sheet-names";
import { getDefaultFormulaFunctionRegistry } from "../function-registry";

describe("defined-name and sheet-name rewrites", () => {
  it("rewrites wide formulas without confusing qualifiers, strings or lexical names", () => {
    const parts = Array.from({length: 1_000}, (_, index) => index % 2 === 0
      ? "'Rate'!Rate" : 'LAMBDA(Rate,Rate+Book!Rate)(1)+"Rate"');
    const input = `  =SUM(${parts.join(", ")})`;
    expect(renameNamedRangeRefsInFormula(input, "Rate", "Tax")).toBe(
      `  =SUM(${parts.map((_, index) => index % 2 === 0
        ? "'Rate'!Tax" : 'LAMBDA(Rate,Rate+Book!Tax)(1)+"Rate"').join(", ")})`,
    );
    expect(renameNamedRangeQualifierRefsInFormula(input, "Rate", "O'Brien")).toBe(
      `  =SUM(${parts.map((part, index) => index % 2 === 0 ? "'O''Brien'!Rate" : part).join(", ")})`,
    );
  });
  it("reports replacement capture without changing lambda or sequential LET bindings", () => {
    const input = '=Rate+LAMBDA(Tax,Rate+Tax)(1)+LET(Tax,Rate,Rate+Tax)+"Rate"';
    expect(renameNamedRangeRefsInFormula(input, "Rate", "Tax", {
      replacementForReference: (_reference, context) => context.replacementIsLexicallyBound ? "Book!Tax" : "Tax",
    })).toBe('=Tax+LAMBDA(Tax,Book!Tax+Tax)(1)+LET(Tax,Tax,Book!Tax+Tax)+"Rate"');
  });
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

  it("renames selected defined-name qualifiers without changing cell references", () => {
    expect(renameNamedRangeQualifierRefsInFormula(
      "='Book One'!Rate+'Book One'!Missing+'Book One'!A1+Sheet1!Rate",
      "Book One",
      "Book Two",
      {
        shouldRename: ({ name }) => name === "Rate",
      },
    )).toBe("='Book Two'!Rate+'Book One'!Missing+'Book One'!A1+Sheet1!Rate");
  });

  it("qualifies local names without touching functions, strings, tables, qualified names, or LAMBDA bindings", () => {
    expect(qualifyNamedRangeRefsInFormula(
      "=SUM(LocalRate)+\"LocalRate\"+Table1[LocalRate]+Other!LocalRate+LAMBDA(LocalRate,LocalRate+1)(2)",
      ["LocalRate", "SUM"],
      "Input Data",
      { functionRegistry: getDefaultFormulaFunctionRegistry() },
    )).toBe(
      "=SUM('Input Data'!LocalRate)+\"LocalRate\"+Table1[LocalRate]+Other!LocalRate+LAMBDA(LocalRate,LocalRate+1)(2)",
    );
  });

  it("respects sequential LET bindings while qualifying outer names", () => {
    expect(qualifyNamedRangeRefsInFormula(
      "=LET(LocalRate,1,LocalRate+1)",
      ["LocalRate"],
      "Input Data",
      { functionRegistry: getDefaultFormulaFunctionRegistry() },
    )).toBe("=LET(LocalRate,1,LocalRate+1)");
    expect(qualifyNamedRangeRefsInFormula(
      "=LET(first,LocalRate,LocalRate,first+1,first+LocalRate+TaxRate)",
      ["LocalRate", "TaxRate"],
      "Input Data",
      { functionRegistry: getDefaultFormulaFunctionRegistry() },
    )).toBe(
      "=LET(first,'Input Data'!LocalRate,LocalRate,first+1,first+LocalRate+'Input Data'!TaxRate)",
    );
  });
});

it("renames sheet qualifiers case-insensitively while preserving strings and quoting", () => {
  expect(renameSheetRefsInFormula('=inputs!A1+INPUTS!B2+"Inputs!C3"+Other!A1', "Inputs", "O'Brien"))
    .toBe('=\'O\'\'Brien\'!A1+\'O\'\'Brien\'!B2+"Inputs!C3"+Other!A1');
});

it("preserves registered LET locals when renaming workbook names", () => {
  expect(renameNamedRangeRefsInFormula("=LET(x,x,y,x+1,LET(x,x+1,x)+y)+x", "x", "Rate", {
    functionRegistry:getDefaultFormulaFunctionRegistry(),
  })).toBe("=LET(x,Rate,y,x+1,LET(x,x+1,x)+y)+Rate");
});

it("visits both expression-range endpoints when rewriting names and qualifiers", () => {
  expect(renameNamedRangeRefsInFormula("=SUM(Anchor#:Other)", "Anchor", "ReportAnchor")).toBe("=SUM(ReportAnchor#:Other)");
  expect(renameNamedRangeQualifierRefsInFormula("=SUM('Old Book'!Anchor#:Other)", "Old Book", "New Book")).toBe("=SUM('New Book'!Anchor#:Other)");
});

it("renames sheet references after doubled-quote strings without editing their contents", () => {
  expect(renameSheetRefsInFormula('="a""Old!A1\\b"&Old!B2', "Old", "New")).toBe('="a""Old!A1\\b"&New!B2');
});
