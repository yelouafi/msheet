import { expect, it, vi } from "vitest";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { decodeDocumentBorders } from "../features/document-borders";
import { prepareCellBorders } from "../features/cell-borders";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const grid = {rows: 10, cols: 10};
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const contribution = (order = 1) => ({order, style: {color: "#ff0000", width: 1, lineStyle: "solid"}});

it("preserves exported shared-edge owners and resumes precedence above both", async () => {
  const runtime = createWorkbookRuntime(grid, () => {});
  expect((await runtime.execute({kind: "cells.borders", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, side: "right", style: {color: "#ff0000"}},
    {row: 0, col: 1, side: "left", style: {color: "#0000ff"}},
  ]})).status).toBe("committed");
  const source = runtime.snapshot().document().sheets["sheet-1"].borderEdges;
  const decoded = decodeDocumentBorders(JSON.parse(JSON.stringify(source)), grid, budget());
  expect(decoded.edges).toEqual(source);
  expect(decoded.nextOrder).toBeGreaterThan(decoded.edges["v:1:0"].end!.order);
  const next = prepareCellBorders(decoded.edges, [{row: 0, col: 0, side: "right", style: {color: "#00ff00"}}], decoded.nextOrder, budget());
  expect(next.edges["v:1:0"].start!.order).toBeGreaterThan(next.edges["v:1:0"].end!.order);
  expect(decoded.edges).toEqual(source);
});

it.each([
  {"h:0:0": {start: contribution()}}, {"h:10:0": {end: contribution()}},
  {"v:0:0": {start: contribution()}}, {"v:10:0": {end: contribution()}},
  {"h:01:0": {start: contribution()}}, {"v:1:0:extra": {start: contribution()}},
  {"h:11:0": {start: contribution()}}, {"h:1:10": {start: contribution()}},
  {"h:1:0": {}}, {"h:1:0": {start: contribution(-1)}},
  {"h:1:0": {start: {order: 1, style: {color: "invalid", width: 1, lineStyle: "solid"}}}},
].map(input => ({input})))("rejects malformed edges or impossible owners: $input", ({input}) => {
  expect(() => decodeDocumentBorders(input, grid, budget())).toThrow(TypeError);
});

it("accepts perimeter owners, preserves width precision, and owns nested styles", () => {
  const item = contribution(); item.style.width = 1.25;
  const input = {"h:0:0": {end: item}, "h:10:0": {start: contribution(8)}};
  const decoded = decodeDocumentBorders(input, grid, budget());
  item.style.width = 99;
  expect(decoded.edges["h:0:0"].end!.style.width).toBe(1.25);
  expect(decoded.nextOrder).toBe(9);
  expect(Object.isFrozen(decoded.edges["h:0:0"].end!.style)).toBe(true);
});

it("rejects accessors and checks allocation before capturing contributions", () => {
  const input = {}, getter = vi.fn(() => ({start: contribution()}));
  Object.defineProperty(input, "h:1:0", {get: getter});
  expect(() => decodeDocumentBorders(input, grid, budget())).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentBorders({"h:1:0": {start: contribution()}}, grid, budget({maxMaterializedCells: 1}))).toThrow("maxMaterializedCells");
});
