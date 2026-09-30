import {expect, it} from "vitest";
import {hasExternalDefinedNameReference} from "../defined-name-external-reference";

it.each(['[@Amount]', 'Sales[Amount]', 'SUM(Sales[[#Data],[Amount]])', '"[Other.xlsx]Sheet1!A1"', '[0]!LocalName', "'[0]'!LocalName"])("does not label local name expression %s as external", expression => {
  expect(hasExternalDefinedNameReference(expression)).toBe(false);
});
it.each(['[1]!Name', '[1]Sheet1!$A$1', '[Other.xlsx]Data!A1', "'[Other book.xlsx]Data sheet'!A1", "'C:\\Reports\\[Other.xlsx]Data'!A1", 'SUM([1]Data!A1,2)', '[1]Sheet1:Sheet3!A1', '[1]Sheet1!A1#'])("identifies external name expression %s", expression => {
  expect(hasExternalDefinedNameReference(expression)).toBe(true);
});
