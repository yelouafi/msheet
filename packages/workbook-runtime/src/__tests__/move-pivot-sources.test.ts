import {expect, it} from "vitest";
import {createPivotRegionSource} from "@msheet/pivot";
import {movePivotSources} from "../features/move-pivot-sources";
import {pivotSourceInputsChanged} from "../features/pivot-source-changes";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {ownData} from "../internal/owned-data";
import type {PivotSource} from "../model/workbook";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const move = {sourceSheetId: "s", targetSheetId: "t", targetSheetName: "Target",
  bounds: {topLeft: {row: 2, col: 2}, bottomRight: {row: 10, col: 4}}, start: {row: 12, col: 6}};
const region = () => ownData(createPivotRegionSource({id: "p", sheetId: "s", headerRow: 2,
  dataRange: {start: {row: 3, col: 2}, end: {row: 10, col: 4}}, fields: [{id: "b", name: "B", sourceColumn: 4}, {id: "a", name: "A", sourceColumn: 2}]}, {rows: 30, cols: 30}));

it("moves whole range sources without changing field identities, refresh policy or revision", () => {
  const source = ownData<Extract<PivotSource, {kind: "range"}>>({id: "p", kind: "range", revision: 7, sheetId: "s", range: {start: move.bounds.topLeft, end: move.bounds.bottomRight},
    fieldIds: ["a", "b", "c"], refreshPolicy: "manual"});
  const next = movePivotSources({p: source}, move, budget()).p;
  expect(next).toMatchObject({sheetId: "t", range: {start: {row: 12, col: 6}, end: {row: 20, col: 8}}, revision: 7,
    fieldIds: ["a", "b", "c"], refreshPolicy: "manual"});
  expect(pivotSourceInputsChanged({source, calculated: null}, {source: next, calculated: null}, budget())).toBe(true);
  expect(source.sheetId).toBe("s");
});

it("moves explicit region fields and headers together while retaining schema order", () => {
  const source = region(), next = movePivotSources({p: source}, move, budget()).p;
  expect(next).toMatchObject({sheetId: "t", headerRow: 12, dataRange: {start: {row: 13, col: 6}, end: {row: 20, col: 8}},
    fields: [{id: "b", name: "B", sourceColumn: 8}, {id: "a", name: "A", sourceColumn: 6}], revision: 1, refreshPolicy: "manual"});
  expect(source.headerRow).toBe(2);
});

it("supports headerless data moves and independent same-sheet row movement", () => {
  const source = region(), headerless = ownData({...source, headerRow: null});
  expect(movePivotSources({p: headerless}, move, budget()).p).toMatchObject({sheetId: "t", headerRow: null, fields: [{sourceColumn: 8}, {sourceColumn: 6}]});
  const dataMove = {...move, targetSheetId: "s", targetSheetName: "Source", bounds: {topLeft: {row: 3, col: 2}, bottomRight: {row: 10, col: 4}}, start: {row: 12, col: 2}};
  expect(movePivotSources({p: source}, dataMove, budget()).p).toMatchObject({headerRow: 2, dataRange: {start: {row: 12, col: 2}, end: {row: 19, col: 4}}});
  const empty = ownData({...source, dataRange: null});
  expect(movePivotSources({p: empty}, move, budget()).p).toMatchObject({sheetId: "t", headerRow: 12, dataRange: null, fields: [{sourceColumn: 8}, {sourceColumn: 6}]});
});

it("rejects partial data, diverging headers, overlapping fields and header/data collisions atomically", () => {
  const source = region(), original = ownData({p: source});
  expect(() => movePivotSources(original, {...move, bounds: {...move.bounds, bottomRight: {row: 5, col: 4}}}, budget())).toThrow(/partial/);
  expect(() => movePivotSources(original, {...move, bounds: {topLeft: {row: 3, col: 2}, bottomRight: {row: 10, col: 4}}}, budget())).toThrow(/geometry/);
  const headerMove = {...move, targetSheetId: "s", targetSheetName: "Source", bounds: {topLeft: {row: 2, col: 2}, bottomRight: {row: 2, col: 4}}, start: {row: 4, col: 2}};
  expect(() => movePivotSources(original, headerMove, budget())).toThrow(/overlaps/);
  const collision = {...headerMove, bounds: {topLeft: {row: 2, col: 2}, bottomRight: {row: 2, col: 2}}, start: {row: 2, col: 4}};
  expect(() => movePivotSources({p: {...source, dataRange: null}}, collision, budget())).toThrow(/overlap/);
  expect(() => movePivotSources(original, move, budget({maxMaterializedCells: 1}))).toThrow(/maxMaterializedCells/);
  expect(original.p).toBe(source);
});

it("leaves table sources and wholly empty geometry unchanged", () => {
  const current = ownData({table: {id: "table", kind: "table" as const, tableId: "t", revision: 3, refreshPolicy: "onSourceChange" as const},
    empty: {...region(), id: "empty", headerRow: null, dataRange: null}});
  expect(movePivotSources(current, move, budget())).toBe(current);
});
