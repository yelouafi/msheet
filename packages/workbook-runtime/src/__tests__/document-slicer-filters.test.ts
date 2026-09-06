import { expect, it } from "vitest";
import { normalizePivotDefinition } from "@msheet/pivot";
import { validateDocumentSlicerFilters } from "../features/document-slicer-filters";
import { decodeDocumentPivots } from "../features/document-pivots";
import { decodeDocumentObjects } from "../decode-document-objects";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const sheets = {s: {gridRows: 20, gridCols: 20}};
const sources = {source: {id: "source", kind: "range" as const, revision: 1, sheetId: "s",
  range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["field"], refreshPolicy: "manual" as const}};
function fixture() {
  const filter = {id: "pivot-slicer-filter:x", kind: "slicerItems", slicerId: "x", fieldId: "field", mode: "include", items: ["Retired", {kind: "number", value: 3}]};
  const pivot = {id: "p", name: "Pivot", sheetId: "s", sourceId: "source", anchor: {row: 0, col: 5},
    definition: {...normalizePivotDefinition({rowFieldIds: [], columnFieldIds: [], measures: [], filters: []}), filters: [filter]}};
  const object = {id: "x", kind: "slicer", name: "Slicer", sheetId: "s", zIndex: 0,
    anchor: {cell: {row: 0, col: 0}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    slicer: {sourceId: "source", fieldId: "field", pivotTableIds: ["p", "q"], selectedMemberKeys: ["number:3", "string:7:Retired"]}};
  return {objects: {x: object}, pivots: {p: pivot, q: {...pivot, id: "q", name: "Other",
    definition: {...pivot.definition, filters: [{...filter, items: [...filter.items]}]}}}};
}
function validate(input: ReturnType<typeof fixture>, options = {}) {
  const pivots = decodeDocumentPivots(input.pivots, sheets, sources, budget());
  const objects = decodeDocumentObjects(input.objects, {sheets, sources, pivots, tables: {}, names: {}}, budget());
  validateDocumentSlicerFilters(objects, pivots, budget(options));
}

it("matches selections by value identity across connected Pivots without requiring current members", () => {
  const input = fixture(), before = JSON.stringify(input);
  expect(() => validate(input)).not.toThrow();
  expect(JSON.stringify(input)).toBe(before);
});

it("distinguishes an absent selection from an explicit empty selection", () => {
  const input = fixture();
  input.objects.x.slicer.selectedMemberKeys = [];
  input.pivots.p.definition.filters[0].items = [];
  input.pivots.q.definition.filters[0].items = [];
  expect(() => validate(input)).not.toThrow();
  input.pivots.p.definition.filters = []; input.pivots.q.definition.filters = [];
  expect(() => validate(input)).toThrow("missing a connected Pivot filter");
  Reflect.deleteProperty(input.objects.x.slicer, "selectedMemberKeys");
  expect(() => validate(input)).not.toThrow();
});

it("rejects divergent values, missing connections, filter modes and orphaned ownership", () => {
  for (const mutate of [
    (input: ReturnType<typeof fixture>) => {input.pivots.p.definition.filters[0].items = ["Other"];},
    (input: ReturnType<typeof fixture>) => {input.pivots.p.definition.filters = [];},
    (input: ReturnType<typeof fixture>) => {input.pivots.p.definition.filters[0].mode = "exclude";},
    (input: ReturnType<typeof fixture>) => {input.pivots.p.definition.filters[0].slicerId = "missing";},
    (input: ReturnType<typeof fixture>) => {input.pivots.p.definition.filters[0].fieldId = "other";},
    (input: ReturnType<typeof fixture>) => {input.pivots.p.definition.filters[0].id = "other";},
    (input: ReturnType<typeof fixture>) => {input.objects.x.slicer.pivotTableIds = ["q"];},
    (input: ReturnType<typeof fixture>) => {Reflect.deleteProperty(input.objects.x.slicer, "selectedMemberKeys");},
    (input: ReturnType<typeof fixture>) => {input.pivots.p.definition.filters[0].items.push("Retired");},
  ]) {
    const input = fixture(); mutate(input);
    expect(() => validate(input)).toThrow(TypeError);
  }
});

it("bounds selection indexes and comparison work with the loading budget", () => {
  expect(() => validate(fixture(), {maxMaterializedCells: 1})).toThrow("Calculation limit");
  expect(() => validate(fixture(), {maxCellReads: 1})).toThrow("Calculation limit");
});
