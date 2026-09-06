import { expect, it } from "vitest";
import type { NamedRange } from "@msheet/core/types";
import { getNamedRangeStorageKey } from "@msheet/core/named-ranges";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { prepareStructuralNameTargets } from "../features/structural-name-targets";
import { decodeDocumentNames } from "../features/document-names";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const name = (label: string, start: number, end: number): NamedRange => ({name: label, sheetId: "s", start: {row: start, col: 1}, end: {row: end, col: 3}});

it("shrinks and moves rectangular targets and keeps completely deleted names as durable errors", () => {
  const names = ownData({Span: name("Span", 0, 5), Gone: name("Gone", 1, 2), Reverse: name("Reverse", 6, 1)});
  const result = prepareStructuralNameTargets(names, "s", "row", new AxisSplice("delete", 10, 1, 3), budget());
  expect(result.Span).toMatchObject({start: {row: 0}, end: {row: 2}});
  expect(result.Reverse).toMatchObject({start: {row: 3}, end: {row: 1}});
  expect(result.Gone).toEqual({...names.Gone, referenceError: "#REF!"});
  const canonical = Object.fromEntries(Object.values(result).map(value => [getNamedRangeStorageKey(value.name, value.scope), value]));
  expect(decodeDocumentNames(canonical, {s: {name: "Sheet", gridRows: 7, gridCols: 10}}, budget())).toEqual(canonical);
  const inserted = prepareStructuralNameTargets(result, "s", "row", new AxisSplice("insert", 7, 1, 3), budget());
  expect(inserted.Gone).toBe(result.Gone);
  expect(names.Gone.referenceError).toBeUndefined();
  expect(names.Span.end.row).toBe(5);
});

it("expands interior column insertion and preserves unrelated and separately-owned definitions", () => {
  const names = ownData({Range: name("Range", 0, 3), Other: {...name("Other", 0, 3), sheetId: "other"},
    Formula: {...name("Formula", 0, 3), refersTo: "=A1", baseCell: {row: 0, col: 0}},
    Pivot: {...name("Pivot", 0, 3), source: {kind: "pivotTableResult" as const, pivotTableId: "p"}},
  });
  const result = prepareStructuralNameTargets(names, "s", "col", new AxisSplice("insert", 10, 2, 4), budget());
  expect(result.Range).toMatchObject({start: {col: 1}, end: {col: 7}});
  for (const key of ["Other", "Formula", "Pivot"] as const) expect(result[key]).toBe(names[key]);
  expect(prepareStructuralNameTargets(names, "absent", "row", new AxisSplice("delete", 10, 1, 1), budget())).toBe(names);
});

it("bounds catalog traversal without exposing a partial result", () => {
  const names = ownData({One: name("One", 2, 3), Two: name("Two", 3, 4)});
  for (const limits of [{maxCellReads: 1}, {maxMaterializedCells: 1}])
    expect(() => prepareStructuralNameTargets(names, "s", "row", new AxisSplice("insert", 10, 0, 1), budget(limits))).toThrow("Calculation limit");
  expect(names.One.start.row).toBe(2);
});

it("preserves unchanged identity and directed endpoints with unrelated generated owners", () => {
  const names = ownData({Reverse: {name: "Reverse", sheetId: "s", start: {row: 3, col: 3}, end: {row: 1, col: 1}}});
  const generated = {sheetName: "Sheet", regions: [{id: "p", range: {start: {row: 5, col: 5}, end: {row: 7, col: 7}}, destination: {row: 5, col: 5}}]};
  expect(prepareStructuralNameTargets(names, "s", "row", new AxisSplice("insert", 10, 9, 1), budget(), generated)).toBe(names);
  for (const axis of ["row", "col"] as const) for (const kind of ["insert", "delete"] as const) {
    const splice = new AxisSplice(kind, 10, 2, 1);
    const destination = {row: 5, col: 5, [axis]: kind === "insert" ? 6 : 4};
    const result = prepareStructuralNameTargets(names, "s", axis, splice, budget(),
      {...generated, regions: [{...generated.regions[0], destination}]});
    expect(result).toEqual(prepareStructuralNameTargets(names, "s", axis, splice, budget()));
  }
  expect(names.Reverse).toEqual({name: "Reverse", sheetId: "s", start: {row: 3, col: 3}, end: {row: 1, col: 1}});
});

it("retains endpoint direction when a generated rectangular target moves or survives deletion", () => {
  const names = ownData({Reverse: {name: "Reverse", sheetId: "s", start: {row: 3, col: 3}, end: {row: 1, col: 1}}});
  const region = {id: "p", range: {start: {row: 0, col: 0}, end: {row: 4, col: 4}}, destination: {row: 0, col: 0}};
  const same = prepareStructuralNameTargets(names, "s", "row", new AxisSplice("delete", 10, 2, 1), budget(), {sheetName: "Sheet", regions: [region]});
  expect(same).toBe(names);
  const moved = prepareStructuralNameTargets(names, "s", "col", new AxisSplice("insert", 10, 0, 2), budget(),
    {sheetName: "Sheet", regions: [{...region, destination: {row: 0, col: 2}}]});
  expect(moved.Reverse).toEqual({...names.Reverse, start: {row: 3, col: 5}, end: {row: 1, col: 3}});
});
