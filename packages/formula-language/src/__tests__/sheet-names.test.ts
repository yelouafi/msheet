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
