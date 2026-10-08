import { expect, it } from "vitest";
import type { SpreadsheetTable } from "@msheet/core/types";
import { SpreadsheetError } from "@msheet/core/errors";
import type { StructuredReferenceNode } from "@msheet/formula/ast";
import { resolveStructuredReferenceBounds, resolveStructuredReferenceFormulaResult } from "../structured-reference-resolution";

const table: SpreadsheetTable = {id: "table", name: "Sales", sheetId: "data", hasHeaders: true, showTotals: true,
  range: {start: {row: 2, col: 4}, end: {row: 6, col: 5}},
  columns: [{id: "item", name: "Item", index: 0}, {id: "amount", name: "Amount", index: 1}]};
const reference = (area: StructuredReferenceNode["area"], columns = ["amount"]): StructuredReferenceNode =>
  ({type: "structuredReference", tableName: "sales", area, columns, span: {start: 0, end: 0}});
const context = {tables: {table}, currentSheetId: "data", currentCell: {row: 4, col: 5}};

it.each([["data", 3, 5], ["headers", 2, 2], ["totals", 6, 6], ["all", 2, 6], ["thisRow", 4, 4]] as const)(
  "resolves %s without enumerating cells", (area, top, bottom) => {
    expect(resolveStructuredReferenceBounds(reference(area), context)).toEqual({sheetId: "data", bounds: {
      topLeft: {row: top, col: 5}, bottomRight: {row: bottom, col: 5},
    }});
  });

it("resolves implicit row references and rejects missing fields or unavailable regions", () => {
  const implicit = {...reference("thisRow"), tableName: undefined};
  expect(resolveStructuredReferenceBounds(implicit, context)).toMatchObject({sheetId: "data", bounds: {topLeft: {row: 4, col: 5}}});
  expect(resolveStructuredReferenceBounds(implicit, {...context, currentSheetId: "other"})).toBeInstanceOf(SpreadsheetError);
  expect(resolveStructuredReferenceBounds(reference("data", ["missing"]), context)).toBeInstanceOf(SpreadsheetError);
  expect(resolveStructuredReferenceBounds(reference("thisRow"), {...context, currentCell: {row: 2, col: 5}})).toBeInstanceOf(SpreadsheetError);
  expect(resolveStructuredReferenceBounds(reference("totals"), {...context, tables: {table: {...table, showTotals: false}}})).toBeInstanceOf(SpreadsheetError);
});

it("uses the captured range reader once and returns detached geometric bounds", () => {
  const calls: unknown[] = [], before = JSON.stringify(table);
  const result = resolveStructuredReferenceFormulaResult(reference("data"), {...context, getRangeValues: (...coordinates) => {
    calls.push(coordinates); return [[{kind: "number", value: 3}], [{kind: "number", value: 7}], [{kind: "number", value: 11}]];
  }});
  expect(calls).toEqual([["data", 3, 5, 5, 5]]);
  expect(result).toMatchObject({kind: "reference", sheet: "data", startRow: 3, startCol: 5, height: 3, width: 1});
  const bounds = resolveStructuredReferenceBounds(reference("all", ["Item", "Amount"]), context);
  if (bounds instanceof SpreadsheetError) throw new Error("Expected bounds");
  bounds.bounds.topLeft.row = 999;
  expect(JSON.stringify(table)).toBe(before);
});
