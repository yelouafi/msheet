import {expect, it} from "vitest";
import {copyRangeBorders, prepareCopyRangeBorders} from "../features/copy-range-borders";
import {ownData} from "../internal/owned-data";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const red = ownData({style: {color: "#ff0000", width: 1, lineStyle: "solid" as const}, order: 2});
const blue = ownData({style: {color: "#0000ff", width: 2, lineStyle: "dashed" as const}, order: 9});
const bounds = {topLeft: {row: 1, col: 1}, bottomRight: {row: 1, col: 1}};
const sheet = <T extends object>(edges: T) => ({edges, rows: 1000000, cols: 1000});
it("reserves new copy precedence while preserving source ordering, ties and outside owners", () => {
  const source = sheet({"v:2:1": {start: red, end: blue}, "v:1:1": {end: red}});
  const target = sheet({"v:4:3": {start: blue}});
  const copied = prepareCopyRangeBorders(source, target, {...bounds, bottomRight: {row: 1, col: 2}}, {row: 3, col: 4}, 10, budget());
  expect(copied.nextOrder).toBe(12);
  expect(copied.edges).toEqual({"v:4:3": {start: blue, end: {...red, order: 10}}, "v:5:3": {start: {...red, order: 10}, end: {...blue, order: 11}}});
  expect(() => prepareCopyRangeBorders(source, target, {...bounds, bottomRight: {row: 1, col: 2}}, {row: 3, col: 4}, Number.MAX_SAFE_INTEGER - 1, budget())).toThrow(/exhausted/);
  expect(target.edges).toEqual({"v:4:3": {start: blue}});
});
it("copies each cell-owned side and retains neighboring contributions at shared edges", () => {
  const source = ownData({"h:1:1": {start: blue, end: red}, "h:2:1": {start: red, end: blue},
    "v:1:1": {start: blue, end: red}, "v:2:1": {start: red, end: blue}});
  const target = ownData({"h:3:4": {start: blue}, "h:4:4": {end: blue}, "v:4:3": {start: blue}, "v:5:3": {end: blue}});
  const result = copyRangeBorders(sheet(source), sheet(target), bounds, {row: 3, col: 4}, budget());
  expect(result).toEqual({"h:3:4": {start: blue, end: red}, "h:4:4": {start: red, end: blue},
    "v:4:3": {start: blue, end: red}, "v:5:3": {start: red, end: blue}});
  expect(result["h:3:4"].end).toBe(red);
  expect(Object.isFrozen(result)).toBe(true);
  expect(target["h:3:4"]).toEqual({start: blue});
});
it("clears blank source sides without erasing adjacent outside owners", () => {
  const target = ownData({"h:3:4": {start: blue, end: red}, "v:5:3": {start: red, end: blue}});
  expect(copyRangeBorders(sheet({}), sheet(target), bounds, {row: 3, col: 4}, budget())).toEqual({"h:3:4": {start: blue}, "v:5:3": {end: blue}});
});
it("uses the original edge map for overlaps and preserves identity for identical copies", () => {
  const edges = ownData({"v:2:1": {start: red, end: blue}});
  const range = {topLeft: {row: 1, col: 1}, bottomRight: {row: 1, col: 2}};
  expect(copyRangeBorders(sheet(edges), sheet(edges), range, {row: 1, col: 2}, budget())).toEqual({"v:2:1": {start: red}, "v:3:1": {start: red, end: blue}});
  expect(copyRangeBorders(sheet(edges), sheet(edges), range, {row: 1, col: 1}, budget())).toBe(edges);
});
it("handles sparse million-row ranges and rejects exhausted work without mutation", () => {
  const edges = ownData({"h:1000000:0": {start: red}}), range = {topLeft: {row: 0, col: 0}, bottomRight: {row: 999999, col: 0}};
  expect(copyRangeBorders(sheet(edges), sheet({}), range, {row: 0, col: 1},
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 2, maxMaterializedCells: 2})))).toEqual({"h:1000000:1": {start: red}});
  expect(() => copyRangeBorders(sheet(edges), sheet(edges), range, {row: 0, col: 1},
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow();
  expect(edges).toEqual({"h:1000000:0": {start: red}});
});
