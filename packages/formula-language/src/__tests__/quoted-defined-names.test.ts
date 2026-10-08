import {expect, it} from "vitest";
import {serializeDefinedName, qualifyNamedRangeRefsInFormula, renameNamedRangeRefsInFormula,
  renameSheetRefsInFormula, invalidateSheetRefsInFormula, renameNamedRangeQualifierRefsInFormula} from "../sheet-names";
import {createFormulaFunctionRegistry} from "@msheet/formula/function-registry";
import {parse} from "@msheet/formula/parser";
import {tokenize} from "@msheet/formula/tokenizer";
const options = {functionRegistry: createFormulaFunctionRegistry([])};

it("preserves the current-workbook name prefix without treating column zero as a book", () => {
  expect(parse(tokenize("[0]!Rate"), options)).toMatchObject({type: "name", qualifier: "[0]", name: "Rate", span: {start: 0, end: 8}});
  expect(parse(tokenize("[0]"), options)).toMatchObject({type: "structuredReference"});
  expect(qualifyNamedRangeRefsInFormula("=Rate", ["Rate"], "[0]", options)).toBe("=[0]!Rate");
  expect(renameNamedRangeRefsInFormula("=[0]!Rate+\"[0]!Rate\"", "Rate", "Tax", options)).toBe("=[0]!Tax+\"[0]!Rate\"");
});

it("serializes name identifiers without confusing them with addresses or booleans", () => {
  for (const name of ["Choices", "A1048577", "ABCD1", "VRAI", "O'Brien"]) {
    const serialized = serializeDefinedName(name), ast = parse(tokenize(serialized), options);
    expect(ast).toMatchObject({type: "name", name, span: {start: 0, end: serialized.length}});
  }
  expect(serializeDefinedName("Choices")).toBe("Choices");
});

it("qualifies and renames whole quoted identifiers without touching literals or lexical bindings", () => {
  expect(qualifyNamedRangeRefsInFormula("='A1048577'+A1+\"A1048577\"", ["A1048577"], "Input Data", options))
    .toBe("='Input Data'!'A1048577'+A1+\"A1048577\"");
  expect(renameNamedRangeRefsInFormula("='VRAI'+Source!'VRAI'", "VRAI", "ABCD1", options)).toBe("='ABCD1'+Source!'ABCD1'");
  expect(renameNamedRangeRefsInFormula("='O''Brien'+2", "O'Brien", "Choices", options)).toBe("=Choices+2");
  expect(qualifyNamedRangeRefsInFormula("=LET('VRAI',2,'VRAI')+'VRAI'", ["VRAI"], "Source", options))
    .toBe("=LET('VRAI',2,'VRAI')+Source!'VRAI'");
});

it("renames and deletes quoted qualified names without leaving quote fragments", () => {
  const formula = "='Input Data'!'A1048577'+Other!'VRAI'";
  expect(renameSheetRefsInFormula(formula, "Input Data", "O'Brien")).toBe("='O''Brien'!'A1048577'+Other!'VRAI'");
  expect(renameNamedRangeQualifierRefsInFormula(formula, "Input Data", "Budget", options)).toBe("=Budget!'A1048577'+Other!'VRAI'");
  expect(invalidateSheetRefsInFormula(formula, "Input Data")).toBe("=#REF!+Other!'VRAI'");
});
