import { expect, it } from "vitest";
import { createPivotRegionSource, normalizePivotDefinition } from "@msheet/pivot";
import type { PivotSource } from "../model/workbook";
import { storeDomainData } from "../model/domain-data";
import { ownData } from "../internal/owned-data";
import { CellShift } from "../internal/cell-shift";
import { prepareCellShiftPivotSource } from "../features/cell-shift-pivot-source";
import { prepareCellShiftPivotSources } from "../prepare-cell-shift-pivot-sources";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const range = ownData<Extract<PivotSource, {kind: "range"}>>({id: "source", kind: "range", revision: 3, sheetId: "s",
  range: {start: {row: 2, col: 1}, end: {row: 8, col: 3}}, fieldIds: ["a", "b", "c"], refreshPolicy: "manual"});
const region = () => ownData(createPivotRegionSource({id: "region", sheetId: "s", headerRow: 2,
  dataRange: {start: {row: 5, col: 1}, end: {row: 8, col: 3}}, fields: [
    {id: "a", name: "A", sourceColumn: 1}, {id: "c", name: "C", sourceColumn: 3}]}, {rows: 20, cols: 10}));

it("reserves fields only inside affected range sources and retains explicit schemas and foreign sources", () => {
  const outside = ownData({...range, id: "outside", range: {start: {row: 12, col: 1}, end: {row: 18, col: 3}}});
  const foreign = ownData({...range, id: "foreign", sheetId: "other"});
  const explicit = region();
  const input = {sources: {source: range, outside, foreign, region: explicit}, pivots: {}, objects: {}};
  const shifted = prepareCellShiftPivotSources(input, "s", new CellShift("insert", "col", 10, 2, 1, 2, 8), 10, budget());
  expect(shifted.sources.source).toMatchObject({fieldIds: ["a", "pivot-field-10", "b", "c"], range: {end: {col: 4}}, revision: 3});
  expect(shifted.sources.region).toMatchObject({fields: [{id: "a", sourceColumn: 1}, {id: "c", sourceColumn: 4}]});
  expect(shifted.sources.outside).toBe(outside); expect(shifted.sources.foreign).toBe(foreign); expect(shifted.nextPivotField).toBe(11);
  const removed = prepareCellShiftPivotSources({...input, sources: shifted.sources}, "s", new CellShift("delete", "col", 10, 2, 1, 2, 8), 11, budget());
  const again = prepareCellShiftPivotSources({...input, sources: removed.sources}, "s", new CellShift("insert", "col", 10, 2, 1, 2, 8), 11, budget());
  expect(again.sources.source).toMatchObject({fieldIds: ["a", "pivot-field-11", "b", "c"]});
});

it("preserves empty region schemas and ignores shifts through gaps while rejecting header/data separation", () => {
  const source = region();
  expect(prepareCellShiftPivotSource(source, new CellShift("insert", "col", 10, 0, 1, 3, 4), [], budget()).source).toBe(source);
  expect(() => prepareCellShiftPivotSource(source, new CellShift("insert", "col", 10, 0, 1, 5, 8), [], budget())).toThrow("separate");
  expect(() => prepareCellShiftPivotSource(source, new CellShift("delete", "col", 10, 0, 1, 6, 8), [], budget())).toThrow("split");
  const empty = prepareCellShiftPivotSource(source, new CellShift("delete", "row", 20, 0, 20, 1, 3), [], budget()).source;
  expect(empty).toMatchObject({kind: "region", headerRow: null, dataRange: null, fields: source.fields});
  expect(prepareCellShiftPivotSource(empty!, new CellShift("insert", "col", 10, 0, 1, 0, 19), [], budget()).source).toBe(empty);
  expect(prepareCellShiftPivotSource(source, new CellShift("delete", "col", 10, 0, 10, 2, 8), [], budget()).source).toBeNull();
});

it("requires header capture and rejects partial sources, insertion overflow and conflicting field reservations", () => {
  expect(() => prepareCellShiftPivotSource(range, new CellShift("delete", "row", 20, 2, 1, 1, 3), [], budget())).toThrow("schema conversion");
  expect(() => prepareCellShiftPivotSource(range, new CellShift("insert", "row", 20, 0, 1, 1, 2), [], budget())).toThrow("split");
  expect(() => prepareCellShiftPivotSource(range, new CellShift("insert", "col", 4, 0, 1, 2, 8), [], budget())).toThrow("discard");
  const collision = ownData({...range, fieldIds: ["a", "pivot-field-1", "c"]});
  expect(() => prepareCellShiftPivotSources({sources: {source: collision}, pivots: {}, objects: {}}, "s",
    new CellShift("insert", "col", 10, 2, 1, 2, 8), 1, budget())).toThrow("already exists");
  expect(() => prepareCellShiftPivotSources({sources: {source: range}, pivots: {}, objects: {}}, "s",
    new CellShift("insert", "col", 10, 2, 1, 2, 8), 10, budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
});

it("rejects source and field retirement used by reports or slicers without changing the original schema", () => {
  const pivot = ownData({id: "p", name: "P", sheetId: "other", sourceId: "source", anchor: {row: 0, col: 0},
    definition: storeDomainData(normalizePivotDefinition({rowFieldIds: ["b"], columnFieldIds: [], filters: [], measures: []}))});
  const slicer = ownData({id: "slicer", name: "Slicer", kind: "slicer" as const, sheetId: "other", zIndex: 0,
    anchor: {cell: {row: 0, col: 0}, offsetX: 0, offsetY: 0, width: 100, height: 100},
    slicer: {sourceId: "source", fieldId: "b", pivotTableIds: [], selectedMemberKeys: []}});
  const inputs: Parameters<typeof prepareCellShiftPivotSources>[0][] = [
    {sources: {source: range}, pivots: {p: pivot}, objects: {}}, {sources: {source: range}, pivots: {}, objects: {slicer}}];
  for (const input of inputs) {
    for (const shift of [new CellShift("delete", "col", 10, 2, 1, 2, 8), new CellShift("delete", "col", 10, 0, 10, 2, 8)])
      expect(() => prepareCellShiftPivotSources(input, "s", shift, 1, budget())).toThrow("still uses");
  }
  expect(range.fieldIds).toEqual(["a", "b", "c"]);
});
