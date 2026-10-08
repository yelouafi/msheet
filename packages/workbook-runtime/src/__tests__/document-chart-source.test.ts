import { expect, it, vi } from "vitest";
import { getNamedRangeStorageKey } from "@msheet/core/named-ranges";
import { decodeDocumentChartSource, decodeDocumentChartRange } from "../features/document-chart-source";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const range = {start: {row: 0, col: 0}, end: {row: 3, col: 1}};
const context: Parameters<typeof decodeDocumentChartSource>[1] = {sheetId: "s", pivotChart: false,
  sheets: {s: {gridRows: 10, gridCols: 10}}, tables: {t: {columns: [{id: "a"}, {id: "b"}]}}, pivots: {p: {id: "p"}},
  names: {Sales: {name: "Sales", sheetId: "s", start: range.start, end: range.end}}};
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const decode = (input: unknown, options = context) => decodeDocumentChartSource(input, options, budget());

it("preserves range and table-source metadata, including explicit column order", () => {
  const input = {kind: "range", orientation: "rows", sheetId: "s", range: {start: {...range.start}, end: {...range.end}}};
  const result = decode(input); expect(result).toEqual(input); input.range.end.row = 9;
  expect(result).toMatchObject({range: {end: {row: 3}}});
  for (const columnIds of [undefined, [], ["b", "a", "b"]]) {
    const input = {kind: "table", orientation: "columns", tableId: "t", includeTotals: false, ...(columnIds === undefined ? {} : {columnIds})};
    expect(decode(input)).toEqual(input);
  }
});

it("retains unresolved ordinary Pivot sources while requiring live PivotChart owners", () => {
  const input = {kind: "pivotTableResult", orientation: "columns", pivotTableId: "retired"};
  expect(decode(input)).toEqual(input);
  expect(() => decode(input, {...context, pivotChart: true})).toThrow("Missing PivotChart");
  expect(decode({...input, pivotTableId: "p"}, {...context, pivotChart: true})).toMatchObject({pivotTableId: "p"});
  expect(() => decode({kind: "table", orientation: "columns", tableId: "t"}, {...context, pivotChart: true})).toThrow("requires");
});

it("resolves names in worksheet scope and rejects formula or deleted targets", () => {
  const key = getNamedRangeStorageKey("Sales", {kind: "workbook"});
  const global = {...context, names: {[key]: context.names.Sales}};
  const source = {kind: "namedRange", orientation: "rows", name: "sales"};
  expect(decode(source, global)).toEqual(source);
  const localKey = getNamedRangeStorageKey("Sales", {kind: "worksheet", sheetId: "s"});
  for (const patch of [{referenceError: "#REF!" as const}, {refersTo: "=1+2"}]) {
    const names = {...global.names, [localKey]: {...context.names.Sales, scope: {kind: "worksheet" as const, sheetId: "s"}, ...patch}};
    expect(() => decode(source, {...context, names})).toThrow("Unresolved");
  }
});

it("rejects invalid geometry, variants and accessor-backed column lists", () => {
  for (const source of [{kind: "range", orientation: "columns", sheetId: "missing", range},
    {kind: "range", orientation: "columns", sheetId: "s", range: {...range, end: {row: 10, col: 1}}},
    {kind: "table", orientation: "diagonal", tableId: "t"}, {kind: "table", orientation: "columns", tableId: "missing"},
    {kind: "table", orientation: "columns", tableId: "t", columnIds: ["missing"]},
    {kind: "table", orientation: "columns", tableId: "t", range},
    {kind: "namedRange", orientation: "columns", name: "Missing"}]) expect(() => decode(source)).toThrow(TypeError);
  expect(() => decodeDocumentChartRange({sheetId: "s", range: {start: range.end, end: range.start}}, context.sheets, budget())).toThrow("Unordered");
  const getter = vi.fn(() => "a"), columns = ["a"]; Object.defineProperty(columns, "0", {get: getter});
  expect(() => decode({kind: "table", orientation: "columns", tableId: "t", columnIds: columns})).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentChartSource({kind: "table", orientation: "columns", tableId: "t", columnIds: ["a"]}, context,
    budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
});

it("owns exact multi-area sources and rejects ambiguous or out-of-grid membership", () => {
  const areas = [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}, {start: {row: 4, col: 0}, end: {row: 5, col: 0}}];
  const input = {kind: "range", orientation: "columns", sheetId: "s", areas};
  const result = decode(input);
  expect(result).toEqual(input);
  areas[0].end.row = 9;
  expect(result).toMatchObject({areas: [{end: {row: 1}}, {end: {row: 5}}]});
  expect(() => decode({...input, range})).toThrow("Ambiguous");
  expect(() => decode({...input, areas: []})).toThrow();
  expect(() => decode({...input, areas: [{start: {row: 0, col: 0}, end: {row: 10, col: 0}}]})).toThrow("outside");
  expect(() => decodeDocumentChartRange({sheetId: "s", areas}, context.sheets, budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
});
