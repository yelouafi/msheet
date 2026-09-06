import { expect, it } from "vitest";
import type { SpreadsheetTable } from "@msheet/core/types";
import { resolvePivotSource, resolvePivotTableSourceGeometry } from "../source";

function table(): SpreadsheetTable {
  return {id: "t", name: "Sales", sheetId: "s", hasHeaders: true, showTotals: true,
    range: {start: {row: 2, col: 4}, end: {row: 6, col: 5}},
    columns: [{id: "stable-b", index: 1, name: " Product "}, {id: "stable-a", index: 0, name: "Amount"}]};
}
const grid = {rows: 100, cols: 100};

it("separates field identities and captions from header, body and totals geometry", () => {
  const source = table(), result = resolvePivotTableSourceGeometry("source", source, grid);
  expect(result).toEqual({sheetId: "s", fields: [{id: "stable-a", name: "Amount", sourceColumn: 4}, {id: "stable-b", name: "Product", sourceColumn: 5}],
    headerRow: 2, dataRange: {start: {row: 3, col: 4}, end: {row: 5, col: 5}}});
  result.fields[0].name = "Changed";
  result.dataRange!.start.row = 99;
  expect(source.columns[1].name).toBe("Amount");
  expect(source.range.start.row).toBe(2);
  expect(source.columns[0].id).toBe("stable-b");
});

it("retains headerless first records and empty-body field schemas", () => {
  const source = table(); source.hasHeaders = false;
  expect(resolvePivotTableSourceGeometry("source", source, grid)).toMatchObject({headerRow: null, dataRange: {start: {row: 2, col: 4}, end: {row: 5, col: 5}}});
  source.range.end.row = 2;
  const totalOnly = resolvePivotTableSourceGeometry("source", source, grid);
  expect(totalOnly.dataRange).toBeNull(); expect(totalOnly.headerRow).toBeNull(); expect(totalOnly.fields).toHaveLength(2);
  source.hasHeaders = true; source.showTotals = false;
  expect(resolvePivotTableSourceGeometry("source", source, grid)).toMatchObject({headerRow: 2, dataRange: null});
});

it("validates all column ownership before invoking cell reads", () => {
  const source = table(); source.columns[0].id = "stable-a";
  let reads = 0;
  expect(() => resolvePivotSource({id: "source", kind: "table", tableId: "t", revision: 0}, {
    grid, hasSheet: () => true, getTable: () => source, getCellData: () => {reads++; return undefined;},
  })).toThrow("duplicate");
  expect(reads).toBe(0);
  const names = table(); names.columns[0].name = "amount";
  expect(() => resolvePivotTableSourceGeometry("source", names, grid)).toThrow("duplicate");
  const indexes = table(); indexes.columns[0].index = 8;
  expect(() => resolvePivotTableSourceGeometry("source", indexes, grid)).toThrow("metadata");
  expect(() => resolvePivotTableSourceGeometry("source", table(), {rows: 3, cols: 100})).toThrow();
});
it("captures range schema using only headers even for very large record regions", async () => {
  const {createPivotRangeSource, resolvePivotRangeSourceGeometry} = await import("../source");
  const source = createPivotRangeSource({id: "range", sheetId: "s", range: {start: {row: 2, col: 4}, end: {row: 999999, col: 5}}, fieldIds: ["a", "b"]});
  const reads: number[][] = [];
  const geometry = resolvePivotRangeSourceGeometry(source, {grid: {rows: 1000000, cols: 10}, getCellData: (_id, row, col) => {
    reads.push([row, col]);
    if (row !== 2) throw new Error("Read a data record");
    return {input: col === 4 ? " Amount " : "TRUE", value: col === 4 ? " Amount " : true};
  }});
  expect(reads).toEqual([[2, 4], [2, 5]]);
  expect(geometry.fields).toEqual([{id: "a", name: "Amount", sourceColumn: 4}, {id: "b", name: "TRUE", sourceColumn: 5}]);
  expect(geometry.dataRange).toEqual({start: {row: 3, col: 4}, end: {row: 999999, col: 5}});
  expect(() => resolvePivotRangeSourceGeometry(source, {grid: {rows: 1000000, cols: 10}, getCellData: () => ({input: "", value: ""})})).toThrow("empty header");
});
