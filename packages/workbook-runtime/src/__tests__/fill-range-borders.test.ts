import {expect, it} from "vitest";
import {fillRangeBorders} from "../features/fill-range-borders";
import {prepareFillRangeGeometry, type FillDirection} from "../features/fill-range-geometry";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const red = {style: {color: "#ff0000", width: 1, lineStyle: "solid" as const}, order: 2};
const blue = {style: {color: "#0000ff", width: 2, lineStyle: "dashed" as const}, order: 9};
const geometry = (direction: FillDirection, size = 3) => prepareFillRangeGeometry({start: {row: 0, col: 0},
  end: {row: direction === "up" || direction === "down" ? size - 1 : 0, col: direction === "left" || direction === "right" ? size - 1 : 0}},
  direction, {rows: 1000000, cols: 1000000}, budget());
it("retains original source and outside owners while replacing both sides of internal edges", () => {
  const edges = {"h:1:0": {start: red, end: blue}, "h:3:0": {start: red, end: blue}};
  const result = fillRangeBorders(edges, geometry("down"), 10, budget());
  expect(result.edges).toEqual({"h:1:0": {start: red}, "h:2:0": {start: {...red, order: 10}},
    "h:3:0": {start: {...red, order: 10}, end: blue}});
  expect(result.nextOrder).toBe(11);
  expect(edges["h:1:0"].end).toBe(blue);
});
it.each([
  {direction: "up" as const, source: "h:2:0", expected: ["h:0:0", "h:1:0"]},
  {direction: "left" as const, source: "v:2:0", expected: ["v:0:0", "v:1:0"]},
  {direction: "right" as const, source: "v:0:0", expected: ["v:1:0", "v:2:0"]},
])("translates owner edges for $direction", ({direction, source, expected}) => {
  const result = fillRangeBorders({[source]: {end: red}}, geometry(direction), 10, budget());
  expect(result.edges).toEqual({[source]: {end: red}, ...Object.fromEntries(expected.map(key => [key, {end: {...red, order: 10}}]))});
});
it("preserves skipped series cells and copies source precedence and ties", () => {
  const edges = {"v:0:0": {end: red}, "v:1:0": {start: blue}, "v:0:1": {end: blue}, "v:0:2": {end: blue}};
  const result = fillRangeBorders(edges, geometry("down"), 20, budget(), coord => coord.row === 1);
  expect(result.edges["v:0:1"]).toEqual({end: {...red, order: 20}});
  expect(result.edges["v:1:1"]).toEqual({start: {...blue, order: 21}});
  expect(result.edges["v:0:2"]).toEqual(edges["v:0:2"]);
  expect(result.nextOrder).toBe(22);
});
it("clears sparse destination owners over a million rows with bounded work", () => {
  const edges = {"h:1000000:0": {start: red, end: blue}};
  const result = fillRangeBorders(edges, geometry("down", 1000000), 10,
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 1, maxMaterializedCells: 2})));
  expect(result.edges).toEqual({"h:1000000:0": {end: blue}});
  expect(result.nextOrder).toBe(10);
});
it("preserves no-op identity and isolates budget and order exhaustion", () => {
  const edges = {"v:0:0": {end: red}};
  expect(fillRangeBorders(edges, geometry("down", 1), 10, budget()).edges).toBe(edges);
  expect(fillRangeBorders(edges, geometry("down"), 10, budget(), () => false).edges).toBe(edges);
  expect(() => fillRangeBorders(edges, geometry("down"), Number.MAX_SAFE_INTEGER, budget())).toThrow("exhausted");
  expect(() => fillRangeBorders(edges, geometry("down"), 10,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("maxMaterializedCells");
  expect(edges).toEqual({"v:0:0": {end: red}});
});
