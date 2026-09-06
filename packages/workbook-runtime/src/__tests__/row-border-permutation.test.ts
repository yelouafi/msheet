import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { prepareRowBorderPermutation } from "../features/row-border-permutation";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { ownData } from "../internal/owned-data";

const bounds = {topLeft: {row: 1, col: 1}, bottomRight: {row: 3, col: 1}};
const budget = () => createCalculationBudget(resolveCalculationLimits());

it("moves cell-owned border sides without moving adjacent outside owners or losing precedence", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.borders", sheetId: "sheet-1", writes: [
    {row: 0, col: 1, side: "bottom", style: {color: "#111111"}},
    {row: 1, col: 1, side: "top", style: {color: "#222222"}},
    {row: 1, col: 1, side: "bottom", style: {color: "#333333"}},
    {row: 2, col: 1, side: "top", style: {color: "#444444"}},
    {row: 4, col: 1, side: "top", style: {color: "#555555"}},
    {row: 1, col: 0, side: "right", style: {color: "#666666"}},
    {row: 1, col: 1, side: "left", style: {color: "#777777"}},
    {row: 1, col: 1, side: "right", style: {color: "#888888"}},
    {row: 1, col: 2, side: "left", style: {color: "#999999"}},
  ]});
  const before = runtime.read().state, edges = before.document.sheets["sheet-1"].borderEdges;
  const moved = prepareRowBorderPermutation(edges, bounds, [3, 2, 1], budget());
  expect(moved["h:1:1"].start).toBe(edges["h:1:1"].start);
  expect(moved["h:1:1"].end).toBeUndefined();
  expect(moved["h:3:1"].end).toBe(edges["h:1:1"].end);
  expect(moved["h:4:1"].start).toBe(edges["h:2:1"].start);
  expect(moved["h:4:1"].end).toBe(edges["h:4:1"].end);
  expect(moved["h:2:1"].end).toBe(edges["h:2:1"].end);
  expect(moved["h:2:1"].start).toBeUndefined();
  expect(moved["v:1:1"].start).toBe(edges["v:1:1"].start);
  expect(moved["v:1:3"].end).toBe(edges["v:1:1"].end);
  expect(moved["v:2:1"].end).toBe(edges["v:2:1"].end);
  expect(moved["v:2:3"].start).toBe(edges["v:2:1"].start);
  expect(prepareRowBorderPermutation(moved, bounds, [3, 2, 1], budget())).toEqual(edges);
  expect(runtime.read().state).toBe(before);
  expect(Object.isFrozen(moved)).toBe(true);
});

it("permutes both contributions on shared edges from their original owners", () => {
  const start = {style: {color: "#111111", width: 1, lineStyle: "solid" as const}, order: 2};
  const end = {style: {color: "#222222", width: 2, lineStyle: "dashed" as const}, order: 9};
  const edges = ownData({"h:2:1": {start, end}});
  const moved = prepareRowBorderPermutation(edges, bounds, [2, 3, 1], budget());
  expect(moved).toEqual({"h:4:1": {start}, "h:1:1": {end}});
  expect(prepareRowBorderPermutation(moved, bounds, [3, 1, 2], budget())).toEqual(edges);
});

it("scales with stored edges rather than empty rectangle area", () => {
  const contribution = {style: {color: "#111111", width: 1, lineStyle: "solid" as const}, order: 1};
  const edges = ownData({"v:100000000:1": {start: contribution}});
  const moved = prepareRowBorderPermutation(edges, {topLeft: {row: 1, col: 0}, bottomRight: {row: 3, col: 100_000_000}}, [3, 2, 1],
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 1, maxMaterializedCells: 4})));
  expect(moved).toEqual({"v:100000000:3": {start: contribution}});
});

it("rejects malformed plans/edges and budget failures without changing source contributions", () => {
  const edges = ownData({"h:2:1": {start: {style: {color: "#111111", width: 1, lineStyle: "solid" as const}, order: 7}}});
  expect(() => prepareRowBorderPermutation(edges, bounds, [1, 1, 3], budget())).toThrow("bijection");
  expect(() => prepareRowBorderPermutation({"h:2bad:1": edges["h:2:1"]}, bounds, [3, 2, 1], budget())).toThrow("canonical");
  expect(() => prepareRowBorderPermutation(edges, bounds, [3, 2, 1], createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 3})))).toThrow();
  expect(edges["h:2:1"].start.order).toBe(7);
  expect(prepareRowBorderPermutation(edges, bounds, [1, 2, 3], budget())).toBe(edges);
});
