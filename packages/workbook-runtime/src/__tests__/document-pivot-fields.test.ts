import { expect, it, vi } from "vitest";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { decodeDocumentPivotFields } from "../features/document-pivot-fields";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const field = () => ({id: "amount", name: "Amount", kind: "number", sourceColumn: 0, displayFormat: "0.00"});
const decode = (input: unknown) => decodeDocumentPivotFields(input, 10, budget());

it("round-trips field metadata captured from a live Pivot source", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}]});
  expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"]},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  const saved = runtime.snapshot().document().results.pivots["pivot-1"].sourceSnapshot.fields;
  expect(decode(JSON.parse(JSON.stringify(saved)))).toEqual(saved);
});

it("preserves temporal and mixed kinds, source-column order and format text", () => {
  const input = ["blank", "boolean", "date", "date-time", "mixed", "number", "text", "time"].map((kind, index) => ({
    id: `field-${index}`, name: ` Field ${index} `, sourceColumn: 9 - index, kind, displayFormat: index === 0 ? "" : "yyyy-mm-dd",
  }));
  const decoded = decode(input);
  expect(decoded).toEqual(input);
  input[0].name = "Changed"; input[1].sourceColumn = 0;
  expect(decoded[0].name).toBe(" Field 0 "); expect(decoded[1].sourceColumn).toBe(8); expect(Object.isFrozen(decoded[0])).toBe(true);
});

it.each([
  {id: ""}, {name: " "}, {kind: undefined}, {kind: "error"}, {sourceColumn: -1}, {sourceColumn: 10}, {sourceColumn: 1.5},
  {displayFormat: false}, {dateGrouping: {sourceFieldId: "date", level: "year"}},
].map(patch => ({patch})))("rejects malformed retained source fields: $patch", ({patch}) => {
  expect(() => decode([{...field(), ...patch}])).toThrow(TypeError);
});

it("rejects duplicate field ownership, getters and resource exhaustion", () => {
  for (const second of [{...field(), name: "Other", sourceColumn: 1}, {...field(), id: "other", sourceColumn: 1, name: "AMOUNT"},
    {...field(), id: "other", name: "Other"}]) expect(() => decode([field(), second])).toThrow(TypeError);
  expect(() => decode([])).toThrow(TypeError); expect(() => decode(new Array(1))).toThrow(TypeError);
  const getter = vi.fn(() => "Amount"), input = field(); Object.defineProperty(input, "name", {get: getter});
  expect(() => decode([input])).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentPivotFields([field(), {...field(), id: "other", name: "Other", sourceColumn: 1}], 10,
    budget({maxMaterializedCells: 1}))).toThrow("maxMaterializedCells");
});
