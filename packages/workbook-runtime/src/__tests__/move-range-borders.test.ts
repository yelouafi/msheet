import {expect, it} from "vitest";
import {moveRangeBorders} from "../features/move-range-borders";
import {ownData} from "../internal/owned-data";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const red = ownData({style: {color: "#ff0000", width: 1, lineStyle: "solid" as const}, order: 2});
const blue = ownData({style: {color: "#0000ff", width: 2, lineStyle: "dashed" as const}, order: 9});
const sheet = <T extends object>(id: string, edges: T) => ({id, edges: ownData(edges), rows: 1_000_000, cols: 1000});
const bounds = {topLeft: {row: 1, col: 1}, bottomRight: {row: 1, col: 2}};

it("moves shared-edge contributions across overlapping ranges without clearing the new destination", () => {
  const source = sheet("a", {"v:1:1": {start: blue, end: red}, "v:2:1": {start: red, end: blue}, "v:3:1": {start: red, end: blue}});
  const result = moveRangeBorders(source, source, bounds, {row: 1, col: 2}, 10, budget());
  expect(result.sourceEdges).toBe(result.targetEdges);
  expect(result.targetEdges).toEqual({"v:1:1": {start: blue}, "v:2:1": {end: {...red, order: 10}},
    "v:3:1": {start: {...red, order: 10}, end: {...blue, order: 11}}, "v:4:1": {start: {...red, order: 10}}});
  expect(result.nextOrder).toBe(12);
  expect(source.edges["v:2:1"]).toEqual({start: red, end: blue});
});

it("retains outside owners on both sheets while transferring every cell-owned side", () => {
  const source = sheet("a", {"h:1:1": {start: blue, end: red}, "h:2:1": {start: red, end: blue},
    "v:1:1": {start: blue, end: red}, "v:2:1": {start: red, end: blue}});
  const target = sheet("b", {"h:3:4": {start: blue}, "h:4:4": {end: blue}, "v:4:3": {start: blue}, "v:5:3": {end: blue}});
  const result = moveRangeBorders(source, target, {...bounds, bottomRight: bounds.topLeft}, {row: 3, col: 4}, 10, budget());
  expect(result.sourceEdges).toEqual({"h:1:1": {start: blue}, "h:2:1": {end: blue}, "v:1:1": {start: blue}, "v:2:1": {end: blue}});
  const placed = {...red, order: 10};
  expect(result.targetEdges).toEqual({"h:3:4": {start: blue, end: placed}, "h:4:4": {start: placed, end: blue},
    "v:4:3": {start: blue, end: placed}, "v:5:3": {start: placed, end: blue}});
  expect(result.nextOrder).toBe(11);
  expect(Object.isFrozen(result.targetEdges)).toBe(true);
});

it("handles reverse overlaps, blank source borders and no-op moves", () => {
  const source = sheet("a", {"v:2:1": {start: red, end: blue}});
  const result = moveRangeBorders(source, source, bounds, {row: 1, col: 0}, 10, budget());
  expect(result.targetEdges).toEqual({"v:1:1": {start: {...red, order: 10}, end: {...blue, order: 11}}});
  const empty = sheet("b", {});
  const cleared = moveRangeBorders(empty, source, bounds, bounds.topLeft, 10, budget());
  expect(cleared.targetEdges).toEqual({}); expect(cleared.nextOrder).toBe(10);
  const unchanged = moveRangeBorders(source, source, bounds, bounds.topLeft, 10, budget());
  expect(unchanged.sourceEdges).toBe(source.edges); expect(unchanged.targetEdges).toBe(source.edges);
  expect(unchanged.nextOrder).toBe(10);
});

it("bounds sparse moves and leaves originals unchanged on order or work exhaustion", () => {
  const source = sheet("a", {"h:1000000:0": {start: red}}), target = sheet("b", {});
  const range = {topLeft: {row: 0, col: 0}, bottomRight: {row: 999999, col: 0}};
  const moved = moveRangeBorders(source, target, range, {row: 0, col: 1}, 10,
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 5, maxMaterializedCells: 10})));
  expect(moved.sourceEdges).toEqual({});
  expect(moved.targetEdges).toEqual({"h:1000000:1": {start: {...red, order: 10}}});
  expect(() => moveRangeBorders(source, target, range, {row: 0, col: 1}, Number.MAX_SAFE_INTEGER, budget())).toThrow(/exhausted/);
  expect(() => moveRangeBorders(source, target, range, {row: 0, col: 1}, 10,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow(/maxMaterializedCells/);
  expect(() => moveRangeBorders(source, {...source, edges: {}}, range, {row: 0, col: 1}, 10, budget())).toThrow(/captured/);
  expect(source.edges).toEqual({"h:1000000:0": {start: red}}); expect(target.edges).toEqual({});
});

it("permits planned same-sheet growth while retaining the captured edge map", () => {
  const original = {...sheet("a", {"h:10:0": {start: red}}), rows: 10};
  const result = moveRangeBorders(original, {...original, rows: 11},
    {topLeft: {row: 9, col: 0}, bottomRight: {row: 9, col: 0}}, {row: 10, col: 0}, 10, budget());
  expect(result.sourceEdges).toBe(result.targetEdges);
  expect(result.targetEdges).toEqual({"h:11:0": {start: {...red, order: 10}}});
  expect(original.edges).toEqual({"h:10:0": {start: red}});
});
