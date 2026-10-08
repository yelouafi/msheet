import { expect, it, vi } from "vitest";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { decodeDocumentTableColumns } from "../features/document-table-columns";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const body = {firstRow: 1, lastRow: 5};
const column = () => ({id: "column_1", name: "Amount", index: 0});
const decode = (input: unknown) => decodeDocumentTableColumns(input, 1, body, budget());

it("round-trips exported column formulas, authored overrides and custom totals", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  expect((await runtime.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 5, col: 0}, name: "Sales"})).status).toBe("committed");
  const table = Object.values(runtime.snapshot().tables)[0];
  expect((await runtime.execute({kind: "table.setColumnFormula", tableId: table.id, columnId: table.columns[0].id, formula: "=B2*2", overridePolicy: "replace"})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 3, col: 0, input: "99"}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "table.setColumnTotal", tableId: table.id, columnId: table.columns[0].id, total: {kind: "formula", formula: "=SUM(B2:B6)"}})).status).toBe("committed");
  const saved = runtime.snapshot().document().tables[table.id].columns;
  expect(decode(JSON.parse(JSON.stringify(saved)))).toEqual(saved);
  expect(saved[0].calculatedFormulaOverrides).toEqual({3: true});
});

it("preserves names, error formulas, total variants and nested input ownership", () => {
  const input = [{...column(), name: " Amount ", calculatedFormula: "=#REF!", calculatedFormulaOverrides: {2: true}, total: {function: "none", customFormula: "=#REF!"}}];
  const decoded = decode(input);
  expect(decoded).toEqual(input);
  input[0].calculatedFormulaOverrides[2] = false;
  expect(decoded[0].calculatedFormulaOverrides?.[2]).toBe(true);
  expect(Object.isFrozen(decoded[0].total)).toBe(true);
  for (const fn of ["none", "sum", "average", "count", "countNums", "min", "max", "stdDev", "var"]) {
    expect(decode([{...column(), total: {function: fn}}])[0].total).toEqual({function: fn});
  }
});

it.each([
  {id: ""}, {name: " "}, {index: 1}, {calculatedFormula: "B2"},
  {calculatedFormula: "=1", calculatedFormulaOverrides: {0: true}},
  {calculatedFormula: "=1", calculatedFormulaOverrides: {6: true}},
  {calculatedFormula: "=1", calculatedFormulaOverrides: {"01": true}},
  {calculatedFormula: "=1", calculatedFormulaOverrides: {2: false}},
  {calculatedFormulaOverrides: {2: true}}, {total: {function: "median"}},
  {total: {function: "none", customFormula: ""}}, {total: {function: "sum", unknown: 1}},
].map(patch => ({patch})))("rejects invalid persisted column metadata: $patch", ({patch}) => {
  expect(() => decode([{...column(), ...patch}])).toThrow(TypeError);
});

it("rejects duplicate identities/names and mismatched column geometry", () => {
  for (const second of [{...column(), index: 1, name: "Other"}, {...column(), id: "other", index: 1, name: "AMOUNT"}]) {
    expect(() => decodeDocumentTableColumns([column(), second], 2, body, budget())).toThrow(TypeError);
  }
  expect(() => decode([])).toThrow(TypeError);
  expect(() => decode(new Array(1))).toThrow(TypeError);
  expect(decodeDocumentTableColumns([{...column(), calculatedFormula: "=1"}], 1, {firstRow: 1, lastRow: 0}, budget())).toHaveLength(1);
  expect(() => decodeDocumentTableColumns([{...column(), calculatedFormula: "=1", calculatedFormulaOverrides: {1: true}}], 1, {firstRow: 1, lastRow: 0}, budget())).toThrow(TypeError);
});

it("rejects nested getters and charges overrides before allocation", () => {
  const getter = vi.fn(() => true), overrides = {};
  Object.defineProperty(overrides, "2", {get: getter});
  expect(() => decode([{...column(), calculatedFormula: "=1", calculatedFormulaOverrides: overrides}])).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentTableColumns([{...column(), calculatedFormula: "=1", calculatedFormulaOverrides: {1: true, 2: true}}], 1, body,
    budget({maxMaterializedCells: 2}))).toThrow("maxMaterializedCells");
});
