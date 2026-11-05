import { expect, it } from "vitest";
import { rewriteFormulaOwnerNames } from "../owner-name-rewrite";

it("rewrites sheet and table names simultaneously without replacement cascades", () => {
  expect(rewriteFormulaOwnerNames('=SUM(Old[Amount],Next[Amount])+Old!A1+Next!A1+"Old[Amount]"', {
    sheets: [{from: "Old", to: "Next"}, {from: "Next", to: "Final"}],
    tables: [{from: "Old", to: "Next"}, {from: "Next", to: "Final"}],
  })).toBe('=SUM(Next[Amount],Final[Amount])+Next!A1+Final!A1+"Old[Amount]"');
});

it("preserves syntax, strings, unrelated names and reference anchors while quoting sheet names", () => {
  expect(rewriteFormulaOwnerNames('  =\'O\'\'Brien\'!$A$1 + sales[[#Data],[Amount]] + local + "sales[Amount]"', {
    sheets: [{from: "o'brien", to: "Copy's sheet"}], tables: [{from: "Sales", to: "Sales_Copy"}],
  })).toBe('  =\'Copy\'\'s sheet\'!$A$1 + Sales_Copy[[#Data],[Amount]] + local + "sales[Amount]"');
  expect(rewriteFormulaOwnerNames("plain text", {sheets: [], tables: []})).toBe("plain text");
  expect(() => rewriteFormulaOwnerNames("=A1", {sheets: [], tables: [{from: "T", to: "A"}, {from: "t", to: "B"}]})).toThrow("Duplicate");
});

it("rewrites owners after doubled-quote strings without editing their contents", () => {
  expect(rewriteFormulaOwnerNames('="a""Old!A1\\b"&Old!B2', {sheets: [{from: "Old", to: "New"}], tables: []}))
    .toBe('="a""Old!A1\\b"&New!B2');
});
