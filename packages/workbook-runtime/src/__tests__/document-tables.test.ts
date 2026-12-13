import { expect, it, vi } from "vitest";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { decodeDocumentTables } from "../features/document-tables";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const sheets = {s: {gridRows: 10, gridCols: 10, merges: {}}};
const table = (id = "t", name = "Sales", col = 0) => ({id, name, sheetId: "s", range: {start: {row: 0, col}, end: {row: 5, col}}, hasHeaders: true,
  columns: [{id: "column_1", name: "Amount", index: 0}]});
const decode = (input: unknown) => decodeDocumentTables(input, sheets, [], budget());

it("round-trips an exported table with totals, style, column formulas and filters", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  expect((await runtime.execute({kind: "table.create", name: "Sales", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 4, col: 1}})).status).toBe("committed");
  const first = Object.values(runtime.snapshot().tables)[0];
  expect((await runtime.execute({kind: "table.setColumnFormula", tableId: first.id, columnId: first.columns[0].id, formula: "=B2", overridePolicy: "replace"})).status).toBe("committed");
  expect((await runtime.execute({kind: "table.setTotalsVisible", tableId: first.id, visible: true})).status).toBe("committed");
  expect((await runtime.execute({kind: "filter.set", target: {kind: "table", sheetId: "sheet-1", tableId: first.id}, criteria: {0: {type: "nonBlank"}}})).status).toBe("committed");
  const source = runtime.snapshot().document();
  expect(decodeDocumentTables(JSON.parse(JSON.stringify(source.tables)), source.sheets, [], budget())).toEqual(source.tables);
});

it("permits table-local column identities and preserves optional flags and sort metadata", () => {
  const input = {t: {...table(), showTotals: false, filter: {criteria: {}, sort: {kind: "value", col: 0, order: "desc"}}}, u: table("u", "Other", 2)};
  const decoded = decode(input);
  expect(decoded).toEqual({...input, t: {...input.t, filter: {...input.t.filter, hiddenRows: {}}}});
  input.t.columns[0].name = "Changed";
  expect(decoded.t.columns[0].name).toBe("Amount"); expect(Object.isFrozen(decoded.t.filter)).toBe(true);
});

it.each([
  {id: "other"}, {name: "A1"}, {sheetId: "missing"}, {hasHeaders: null}, {showTotals: "yes"},
  {range: {start: {row: 5, col: 0}, end: {row: 0, col: 0}}},
  {range: {start: {row: 0, col: 0}, end: {row: 10, col: 0}}},
  {style: {showHeaderRow: true}}, {filter: {criteria: {1: {type: "blank"}}}},
  {hasHeaders: true, showTotals: true, range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}},
].map(patch => ({patch})))("rejects malformed persisted tables: $patch", ({patch}) => {
  expect(() => decode({t: {...table(), ...patch}})).toThrow(TypeError);
});

it("rejects shared namespace and placement conflicts but permits identical ranges on different sheets", () => {
  expect(() => decodeDocumentTables({t: table()}, sheets, ["SALES"], budget())).toThrow("identity");
  expect(() => decode({t: table(), u: table("u", "sales", 2)})).toThrow("identity");
  expect(() => decode({t: table(), u: table("u", "Other")})).toThrow("overlap");
  expect(() => decodeDocumentTables({t: table()}, {s: {...sheets.s, merges: {m: {start: {row: 5, col: 0}, end: {row: 6, col: 1}}}}}, [], budget())).toThrow("merge");
  const input = {t: table(), u: {...table("u", "Other"), sheetId: "other"}};
  expect(decodeDocumentTables(input, {...sheets, other: sheets.s}, [], budget())).toEqual(input);
});

it("rejects nested accessors and bounds placement comparisons under the shared budget", () => {
  const getter = vi.fn(() => true), input = table(); Object.defineProperty(input, "hasHeaders", {get: getter});
  expect(() => decode({t: input})).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  const inputTables = {t: table(), u: table("u", "Other", 2), v: table("v", "Third", 4)};
  expect(() => decodeDocumentTables(inputTables, sheets, [], budget({maxDependencyEdges: 1}))).toThrow("maxDependencyEdges");
  expect(decode(inputTables)).toEqual(inputTables);
});
