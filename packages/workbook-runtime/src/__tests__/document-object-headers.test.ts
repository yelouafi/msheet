import { expect, it, vi } from "vitest";
import { decodeDocumentObjectHeaders } from "../features/document-object-headers";
import { restoreDocumentIdentities } from "../restore-document-identities";
import { createEmptyWorkbook } from "../model/create-workbook";
import { ownData } from "../internal/owned-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const object = () => ({id: "sheet-object-50", kind: "chart" as const, name: " Report ", sheetId: "sheet-1", zIndex: 4,
  anchor: {cell: {row: 2, col: 3}, offsetX: -5, offsetY: 8, width: 360, height: 240}});
const decode = (input: unknown) => decodeDocumentObjectHeaders(input, {"sheet-1": {gridRows: 10, gridCols: 10}}, budget());

it("preserves signed offsets, name text and shared z-orders without retaining payloads", () => {
  const first = object(), second = {...object(), id: "other", kind: "image" as const, image: {data: "deferred"}};
  const headers = decode({[first.id]: first, other: second});
  expect(headers[first.id]).toEqual(first); expect(headers.other).not.toHaveProperty("image");
  first.anchor.cell.row = 8;
  expect(headers[first.id].anchor.cell.row).toBe(2);
  expect(Object.isFrozen(headers.other.anchor)).toBe(true);
});

it("rejects invalid ownership, geometry and mixed payloads", () => {
  for (const patch of [{id: "wrong"}, {kind: "unknown"}, {sheetId: "missing"}, {name: " "}, {zIndex: -1}, {zIndex: 0.5},
    {image: {}}, {anchor: {...object().anchor, width: 23}}, {anchor: {...object().anchor, offsetX: 0.5}},
    {anchor: {...object().anchor, cell: {row: 10, col: 0}}}, {anchor: {...object().anchor, height: Infinity}}]) {
    expect(() => decode({"sheet-object-50": {...object(), ...patch}})).toThrow(TypeError);
  }
});

it("rejects nested accessors and budget exhaustion", () => {
  const input = object(), getter = vi.fn(() => 3); Object.defineProperty(input.anchor.cell, "row", {get: getter});
  expect(() => decode({[input.id]: input})).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentObjectHeaders({a: {...object(), id: "a"}, b: {...object(), id: "b"}},
    {"sheet-1": {gridRows: 10, gridCols: 10}}, budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
});

it("reserves legacy sheet-object IDs during allocator restoration", () => {
  const state = createEmptyWorkbook(), chart = object();
  const document = ownData({...state.document, sheetObjects: {[chart.id]: chart}});
  expect(restoreDocumentIdentities(document, {}, 1, budget()).nextObject).toBe(51);
});
