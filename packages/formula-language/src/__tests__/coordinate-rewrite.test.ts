import { expect, it } from "vitest";
import { rewriteFormulaReferenceCoordinates } from "../reference-transform";
import { parse } from "@msheet/formula/parser";
import { tokenize } from "@msheet/formula/tokenizer";

it("serializes disjoint projections as one qualified reference argument", () => {
  const formula = rewriteFormulaReferenceCoordinates("=SUM('My sheet'!$A1:'My sheet'!B$9,42)", {
    hostSheetName: "Host", targetSheetName: "My sheet", mapRange: () => ({areas: [
      {start: {row: 0, col: 0}, end: {row: 2, col: 1}},
      {start: {row: 8, col: 0}, end: {row: 8, col: 1}},
    ]}),
  });
  expect(formula).toBe("=SUM(('My sheet'!$A1:B$3,'My sheet'!$A9:B$9),42)");
  const ast = parse(tokenize(formula.slice(1)));
  expect(ast).toMatchObject({type: "call", args: [{type: "union", areas: [{type: "range"}, {type: "range"}]}, {type: "number"}]});
});

it("keeps single-area syntax and treats an empty projection as a broken reference", () => {
  const options = {hostSheetName: "S", targetSheetName: "S"};
  expect(rewriteFormulaReferenceCoordinates("= S!A1 : S!B2", {...options, mapRange: (start, end) => ({areas: [{start, end}]})})).toBe("= S!A1 : S!B2");
  expect(rewriteFormulaReferenceCoordinates("=S!A1:B2", {...options, mapRange: () => ({areas: []})})).toBe("=#REF!");
  expect(() => rewriteFormulaReferenceCoordinates("=A1", {...options, mapRange: () => ({areas: [
    {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, {start: {row: 2, col: 0}, end: {row: 2, col: 0}},
  ]})})).toThrow("single reference");
});

it("passes coordinates independently of anchors and preserves untouched syntax", () => {
  const ranges: unknown[] = [];
  const result = rewriteFormulaReferenceCoordinates('= SUM(\'My sheet\'!$A$1 : B2) + "A1" + Sales[A1]', {
    hostSheetName: "My sheet", targetSheetName: "my SHEET", mapRange(start, end) {
      ranges.push([start, end]);
      expect(Object.isFrozen(start)).toBe(true);
      return {start: {...start, row: start.row + 2}, end: {...end, row: end.row + 2}};
    },
  });
  expect(result).toBe('= SUM(\'My sheet\'!$A$3 : B4) + "A1" + Sales[A1]');
  expect(ranges).toEqual([[{row: 0, col: 0}, {row: 1, col: 1}]]);
});

it("invalidates a whole qualified range and leaves unrelated sheets and literals intact", () => {
  const options = {hostSheetName: "Host", targetSheetName: "Data", mapRange: () => null};
  expect(rewriteFormulaReferenceCoordinates("=Data!A1:Data!B2+Other!A1+A1", options)).toBe("=#REF!+Other!A1+A1");
  expect(rewriteFormulaReferenceCoordinates("plain text", options)).toBe("plain text");
});

it("rejects invalid coordinate projections and expansion of a single reference", () => {
  for (const range of [
    {start: {row: -1, col: 0}, end: {row: 0, col: 0}},
    {start: {row: 0, col: 0}, end: {row: 1, col: 0}},
    {start: {row: Infinity, col: 0}, end: {row: Infinity, col: 0}},
  ]) expect(() => rewriteFormulaReferenceCoordinates("=A1", {hostSheetName: "S", targetSheetName: "S", mapRange: () => range})).toThrow(TypeError);
});

it("exposes immutable anchoring and effective sheet ownership for reference analysis", () => {
  const seen: unknown[] = [];
  const formula = "=$A1+Other!B$2";
  expect(rewriteFormulaReferenceCoordinates(formula, {hostSheetName: "Host", targetSheetName: null, mapRange(start, end, metadata) {
    expect(Object.isFrozen(metadata)).toBe(true);
    expect(Object.isFrozen(metadata.start)).toBe(true);
    seen.push(metadata);
    return {start, end};
  }})).toBe(formula);
  expect(seen).toEqual([
    {sheetName: "Host", start: {absRow: false, absCol: true}, end: {absRow: false, absCol: true}},
    {sheetName: "Other", start: {absRow: true, absCol: false}, end: {absRow: true, absCol: false}},
  ]);
});

it.each([
  "=SUM('Target Sheet'!D5:Other!F7)",
  "=SUM(Other!D5:'Target Sheet'!F7)",
  "=SUM(D5:Other!F7)",
])("preserves a mixed-sheet pair without mapping either endpoint: %s", formula => {
  const mapped: unknown[] = [];
  expect(rewriteFormulaReferenceCoordinates(formula + "+'Target Sheet'!E5", {
    hostSheetName: "Target Sheet", targetSheetName: "Target Sheet",
    mapRange(start, end) {mapped.push([start, end]); return {start: {...start, row: start.row + 1}, end: {...end, row: end.row + 1}};},
  })).toBe(formula + "+'Target Sheet'!E6");
  expect(mapped).toEqual([[{row: 4, col: 4}, {row: 4, col: 4}]]);
});

it("visits both mixed-sheet endpoints for analysis while preserving the range text", () => {
  const endpoints: unknown[] = [];
  const formula = "=SUM(Sheet1!$C1:Sheet2!D$3)>0";
  expect(rewriteFormulaReferenceCoordinates(formula, {hostSheetName: "Sheet1", targetSheetName: null,
    mapRange: (start, end) => ({start, end}),
    visitMixedSheetEndpoint: (point, flags) => {endpoints.push({point, flags});},
  })).toBe(formula);
  expect(endpoints).toEqual([
    {point: {row: 0, col: 2}, flags: {sheetName: "Sheet1", absRow: false, absCol: true}},
    {point: {row: 2, col: 3}, flags: {sheetName: "Sheet2", absRow: true, absCol: false}},
  ]);
});
