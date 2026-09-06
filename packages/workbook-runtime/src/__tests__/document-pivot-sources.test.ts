import { expect, it, vi } from "vitest";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { decodeDocumentPivotSources } from "../features/document-pivot-sources";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const sheets = {s: {gridRows: 10, gridCols: 10}}, tables = {t: {id: "t"}};
const source = () => ({id: "p", kind: "range", revision: 3, refreshPolicy: "manual", sheetId: "s",
  range: {start: {row: 0, col: 0}, end: {row: 5, col: 1}}, fieldIds: ["group", "amount"]});
const decode = (input: unknown) => decodeDocumentPivotSources(input, sheets, tables, budget());

it("decodes an exported manual source without refreshing its older retained result", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Group"}, {row: 0, col: 1, input: "Amount"}, {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "3"},
  ]});
  expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, fieldIds: ["group", "amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["group"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  const before = runtime.snapshot().document();
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "99"}]});
  const after = runtime.snapshot().document();
  expect(decodeDocumentPivotSources(JSON.parse(JSON.stringify(after.pivotSources)), after.sheets, after.tables, budget())).toEqual(after.pivotSources);
  expect(after.results.pivots).toEqual(before.results.pivots);
  expect(after.results.pivots["pivot-1"].sourceSnapshot.records[0].amount).toEqual({kind: "number", value: 3});
});

it("retains explicit headerless/empty geometry, table owners and immutable field order", () => {
  const region = {id: "r", kind: "region", revision: 7, refreshPolicy: "onSourceChange", sheetId: "s", headerRow: null, dataRange: null,
    fields: [{id: "amount", name: " Amount ", sourceColumn: 3}, {id: "group", name: "Group", sourceColumn: 1}]};
  const input = {p: source(), r: region, t: {id: "t", kind: "table", revision: 2, refreshPolicy: "manual", tableId: "t"}};
  const decoded = decode(input);
  expect(decoded).toEqual(input);
  region.fields[0].name = "Changed"; input.p.fieldIds.reverse();
  expect(decoded.r).toMatchObject({fields: [{id: "amount", name: " Amount "}, {id: "group"}]});
  expect(decoded.p).toMatchObject({fieldIds: ["group", "amount"]});
  expect(Object.isFrozen(decoded.r)).toBe(true);
});

it.each([
  {id: "other"}, {revision: 0}, {revision: 1.5}, {refreshPolicy: "auto"}, {sheetId: "missing"},
  {fieldIds: ["group"]}, {fieldIds: ["group", "group"]}, {fieldIds: ["group", ""]},
  {range: {start: {row: 5, col: 0}, end: {row: 0, col: 1}}},
  {range: {start: {row: 0, col: 0}, end: {row: 10, col: 1}}}, {tableId: "t"},
].map(patch => ({patch})))("rejects malformed persisted range sources: $patch", ({patch}) => {
  expect(() => decode({p: {...source(), ...patch}})).toThrow();
});

it("rejects invalid region ownership, duplicate schema and nonexistent table sources", () => {
  const region = {id: "p", kind: "region", revision: 1, refreshPolicy: "manual", sheetId: "s", headerRow: 0,
    dataRange: {start: {row: 1, col: 0}, end: {row: 3, col: 1}}, fields: [{id: "a", name: "A", sourceColumn: 0}]};
  for (const patch of [{headerRow: 1}, {fields: [{id: "a", name: "A", sourceColumn: 2}]}, {fields: []},
    {fields: [{id: "a", name: "A", sourceColumn: 0}, {id: "b", name: "A", sourceColumn: 1}]}]) {
    expect(() => decode({p: {...region, ...patch}})).toThrow();
  }
  expect(() => decode({p: {id: "p", kind: "table", revision: 1, refreshPolicy: "manual", tableId: "missing"}})).toThrow("table");
});

it("rejects accessor-backed source fields and shares allocation limits", () => {
  const getter = vi.fn(() => "group"), fieldIds = ["group", "amount"];
  Object.defineProperty(fieldIds, "0", {get: getter});
  expect(() => decode({p: {...source(), fieldIds}})).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentPivotSources({p: source()}, sheets, tables, budget({maxMaterializedCells: 2}))).toThrow("maxMaterializedCells");
});
