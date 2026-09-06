import { expect, it, vi } from "vitest";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { decodeDocumentPivotRecords } from "../features/document-pivot-records";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const range = {start: {row: 2, col: 0}, end: {row: 3, col: 1}};
const decode = (records: unknown, rows: unknown = [2, 3]) => decodeDocumentPivotRecords(records, rows, ["a", "b"], range, budget());

it("decodes a manual Pivot's retained records after the worksheet source changes", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}]});
  expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "99"}]});
  const source = JSON.parse(JSON.stringify(runtime.snapshot().document().results.pivots["pivot-1"].sourceSnapshot));
  const decoded = decodeDocumentPivotRecords(source.records, source.sourceRows, ["amount"], source.dataRange, budget());
  expect(decoded).toEqual({records: [{amount: {kind: "number", value: 3}}], sourceRows: [1]});
});

it("preserves blank, boolean, numeric and error records with immutable ownership", () => {
  const input = [{a: null, b: false}, {a: {kind: "number", value: 2}, b: {kind: "error", type: "#REF!", message: "saved"}}];
  const decoded = decode(input);
  expect(decoded.records).toEqual(input);
  input[1].a!.value = 99;
  expect(decoded.records[1].a).toEqual({kind: "number", value: 2});
  expect(Object.isFrozen(decoded.records[1])).toBe(true);
  expect(decodeDocumentPivotRecords([], [], ["a"], null, budget())).toEqual({records: [], sourceRows: []});
});

it.each([
  [{a: null, b: null}], [{a: null}, {a: null, b: null}], [{a: null, b: null, extra: true}, {a: null, b: null}],
  [{a: undefined, b: null}, {a: null, b: null}], [{a: 1, b: null}, {a: null, b: null}], new Array(2),
].map(records => ({records})))("rejects malformed captured records: $records", ({records}) => {
  expect(() => decode(records)).toThrow(TypeError);
});

it("rejects displaced source rows, getters and allocation/read exhaustion", () => {
  const records = [{a: null, b: null}, {a: null, b: null}];
  for (const rows of [[2, 2], [3, 2], [2, 4], new Array(2)]) expect(() => decode(records, rows)).toThrow(TypeError);
  const getter = vi.fn(() => null); Object.defineProperty(records[1], "b", {get: getter});
  expect(() => decode(records)).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentPivotRecords(new Array(2), new Array(2), ["a", "b"], range, budget({maxMaterializedCells: 7}))).toThrow("maxMaterializedCells");
  expect(() => decodeDocumentPivotRecords([{a: null, b: null}, {a: null, b: null}], [2, 3], ["a", "b"], range, budget({maxCellReads: 3}))).toThrow("maxCellReads");
});
