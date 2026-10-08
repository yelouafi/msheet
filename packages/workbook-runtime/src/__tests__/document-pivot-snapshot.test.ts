import { expect, it, vi } from "vitest";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { decodeDocumentPivotSnapshot } from "../features/document-pivot-snapshot";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const decode = (input: unknown) => decodeDocumentPivotSnapshot(input, budget());
const snapshot = () => ({source: {id: "source", kind: "range", revision: 2, refreshPolicy: "manual", sheetId: "retired",
  range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"]},
  sheetId: "retired", headerRow: 0, dataRange: {start: {row: 1, col: 0}, end: {row: 2, col: 0}},
  fields: [{id: "amount", name: "Amount", kind: "number", sourceColumn: 0}],
  records: [{amount: {kind: "number", value: 3}}, {amount: {kind: "number", value: 4}}], sourceRows: [1, 2]});

it("round-trips a complete historical source capture after newer worksheet edits", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}]});
  expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  const saved = runtime.snapshot().document().results.pivots["pivot-1"].sourceSnapshot;
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "99"}]});
  expect(decode(JSON.parse(JSON.stringify(saved)))).toEqual(saved);
});

it("preserves retired table identities and empty headerless explicit regions", () => {
  const table = {...snapshot(), source: {id: "source", kind: "table", tableId: "retired-table", revision: 2, refreshPolicy: "manual"}};
  expect(decode(table)).toEqual(table);
  const region = {source: {id: "source", kind: "region", revision: 2, refreshPolicy: "manual", sheetId: "retired", headerRow: null, dataRange: null,
    fields: [{id: "amount", name: "Amount", sourceColumn: 5}]}, sheetId: "retired", headerRow: null, dataRange: null,
    fields: [{id: "amount", name: "Amount", kind: "blank", sourceColumn: 5}], records: [], sourceRows: []};
  expect(decode(region)).toEqual(region);
});

it.each([
  {sheetId: "different"}, {headerRow: 3}, {dataRange: {start: {row: 1, col: 0}, end: {row: 3, col: 0}}},
  {fields: [{id: "other", name: "Amount", kind: "number", sourceColumn: 0}]},
  {fields: [{id: "amount", name: "Amount", kind: "number", sourceColumn: 1}]},
  {fields: [{id: "amount", name: "Amount", kind: "blank", sourceColumn: 0}]},
  {fields: [{id: "amount", name: "Amount", kind: "text", sourceColumn: 0}]},
  {sourceRows: [2, 1]}, {records: [{amount: null}]},
].map(patch => ({patch})))("rejects inconsistent retained snapshots: $patch", ({patch}) => {
  expect(() => decode({...snapshot(), ...patch})).toThrow();
});

it("owns historical data and rejects nested accessors and budget exhaustion", () => {
  const input = snapshot(), decoded = decode(input);
  input.source.fieldIds[0] = "changed"; input.records[0].amount.value = 99;
  expect(decoded.source).toMatchObject({fieldIds: ["amount"]}); expect(decoded.records[0].amount).toEqual({kind: "number", value: 3});
  const getter = vi.fn(() => 2), source = snapshot().source; Object.defineProperty(source, "revision", {get: getter});
  expect(() => decode({...snapshot(), source})).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentPivotSnapshot(snapshot(), budget({maxCellReads: 3}))).toThrow("maxCellReads");
  expect(Object.isFrozen(decoded.records[0])).toBe(true);
});
