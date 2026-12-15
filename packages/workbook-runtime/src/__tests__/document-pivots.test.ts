import { expect, it, vi } from "vitest";
import { normalizePivotDefinition } from "@msheet/pivot";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { decodeDocumentPivots } from "../features/document-pivots";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const sheets = {s: {gridRows: 10, gridCols: 10}}, sources = {source: {id: "source"}};
const pivot = () => ({id: "p", name: "Sales", sourceId: "source", sheetId: "s", anchor: {row: 0, col: 0},
  definition: normalizePivotDefinition({rowFieldIds: [], columnFieldIds: [], filters: [], measures: []})});
const decode = (input: unknown) => decodeDocumentPivots(input, sheets, sources, budget());

it("round-trips the exported catalog with its complete definition and stable owner links", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}]});
  expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"]},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  const source = runtime.snapshot().document();
  expect(decodeDocumentPivots(JSON.parse(JSON.stringify(source.pivotTables)), source.sheets, source.pivotSources, budget())).toEqual(source.pivotTables);
});

it("preserves shared source ownership and owns nested anchors and definitions", () => {
  const input = {p: pivot(), q: {...pivot(), id: "q", name: "Other", anchor: {row: 5, col: 5}}};
  const decoded = decode(input);
  expect(decoded).toEqual(input);
  input.p.anchor.row = 9; input.p.definition.style.bandedRows = true;
  expect(decoded.p.anchor.row).toBe(0); expect(decoded.p.definition.style.bandedRows).toBe(false);
  expect(Object.isFrozen(decoded.p.definition.style)).toBe(true);
});

it.each([
  {id: "other"}, {name: " "}, {sourceId: "missing"}, {sourceId: "toString"}, {sheetId: "missing"},
  {anchor: {row: 10, col: 0}}, {anchor: {row: 0, col: -1}}, {anchor: {row: 0.5, col: 0}},
  {definition: {}}, {resultRevision: 2},
].map(patch => ({patch})))("rejects malformed Pivot owners: $patch", ({patch}) => {
  expect(() => decode({p: {...pivot(), ...patch}})).toThrow(TypeError);
});

it("rejects duplicate names, nested accessors and late definition budget exhaustion", () => {
  expect(() => decode({p: pivot(), q: {...pivot(), id: "q", name: " SALES "}})).toThrow(TypeError);
  const getter = vi.fn(() => 0), anchor = {col: 0}; Object.defineProperty(anchor, "row", {get: getter});
  expect(() => decode({p: {...pivot(), anchor}})).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentPivots({p: pivot(), q: {...pivot(), id: "q", name: "Other", definition: {...pivot().definition, collapsedRowMemberIds: new Array(1000)}}},
    sheets, sources, budget({maxMaterializedCells: 10}))).toThrow("maxMaterializedCells");
});

it.each(["sales", " Sales ", "SALES"])("rejects a same-sheet native duplicate %s", name => {
  expect(() => decode({p: pivot(), q: {...pivot(), id: "q", name}})).toThrow("Invalid Pivot identity, source or destination.");
});

it("decodes same-named native pivots on distinct sheets", () => {
  const input = {p: pivot(), q: {...pivot(), id: "q", sheetId: "other"}};
  expect(decodeDocumentPivots(input, {...sheets, other: {gridRows: 10, gridCols: 10}}, sources, budget())).toEqual(input);
});
