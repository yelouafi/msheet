import { storeDomainData } from "../model/domain-data";
import { expect, it, vi } from "vitest";
import { normalizePivotDefinition } from "@msheet/pivot";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { decodeDocumentPivotDefinition } from "../features/document-pivot-definition";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const definition = () => normalizePivotDefinition({rowFieldIds: ["group"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]});
const decode = (input: unknown) => decodeDocumentPivotDefinition(input, budget());

it("round-trips the complete definition exported by a real Pivot", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Group"}, {row: 0, col: 1, input: "Amount"}, {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "3"}]});
  expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, fieldIds: ["group", "amount"]}, definition: storeDomainData(definition())})).status).toBe("committed");
  const saved = runtime.snapshot().document().pivotTables["pivot-1"].definition;
  expect(decode(JSON.parse(JSON.stringify(saved)))).toEqual(saved);
});

it("preserves every presentation field and nested rule order without defaulting", () => {
  const input = {...definition(), columnFieldIds: ["year"], collapsedRowMemberIds: ["retained-row"], collapsedColumnMemberIds: ["retained-column"],
    grandTotalMode: "off", reportLayout: "outline", repeatItemLabels: false, showItemsWithNoDataFieldIds: ["group"],
    subtotals: [{fieldId: "group", mode: "automatic"}], sort: [{fieldId: "group", direction: "descending", by: {kind: "value", measureId: "sum"}}],
    style: {styleId: "mediumGreen", showRowHeaders: false, showColumnHeaders: true, bandedRows: true, bandedColumns: false}};
  const decoded = decode(input);
  expect(decoded).toEqual(input);
  input.collapsedRowMemberIds.push("changed"); input.sort[0].by.measureId = "other";
  expect(decoded.collapsedRowMemberIds).toEqual(["retained-row"]);
  expect(decoded.sort[0].by).toEqual({kind: "value", measureId: "sum"});
  expect(Object.isFrozen(decoded.sort[0])).toBe(true);
});

it.each([
  {style: undefined}, {repeatItemLabels: undefined}, {reportLayout: "unknown"}, {grandTotalMode: null},
  {columnFieldIds: ["group"]}, {rowFieldIds: ["group", "group"]}, {collapsedRowMemberIds: ["x", "x"]},
  {subtotals: [{fieldId: "group", mode: "automatic"}, {fieldId: "group", mode: "none"}]},
  {sort: [{fieldId: "group", direction: "ascending", by: {kind: "label", measureId: "sum"}}]},
].map(patch => ({patch})))("rejects incomplete or malformed saved definitions: $patch", ({patch}) => {
  expect(() => decode({...definition(), ...patch})).toThrow(TypeError);
});

it("rejects getters and late nested allocation failures under a single budget", () => {
  const input = definition(), getter = vi.fn(() => []); Object.defineProperty(input, "sort", {get: getter});
  expect(() => decode(input)).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentPivotDefinition({...definition(), collapsedColumnMemberIds: new Array(1000)}, budget({maxMaterializedCells: 10}))).toThrow("maxMaterializedCells");
  expect(decode(definition())).toEqual(definition());
});
