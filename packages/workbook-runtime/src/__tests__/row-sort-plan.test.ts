import {concreteEffectiveFormat} from "../model/resolved-format";
import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { prepareRowSortPlan } from "../features/row-sort-plan";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { WorksheetFilterSort } from "@msheet/core/types";

async function fixture(inputs: string[]) {
  const runtime = new WorkbookRuntime({rows: 20, cols: 5}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: inputs.map((input, row) => ({row, col: 0, input}))});
  return runtime;
}
function input(runtime: WorkbookRuntime, count: number, keys: readonly WorksheetFilterSort[]) {
  const state = runtime.read().state;
  return {range: {start: {row: 0, col: 0}, end: {row: count - 1, col: 1}}, grid: {rows: 20, cols: 5}, keys, visibleRows: Array.from({length: count}, (_, row) => row), locale: "en-US",
    cells: state.document.sheets["sheet-1"].cells, calculated: state.calculation.cells["sheet-1"]};
}
const budget = () => createCalculationBudget(resolveCalculationLimits());

it("orders typed values and evaluated keys stably, keeping blanks last in both directions", async () => {
  const runtime = await fixture(["10", "2", "item10", "item2", "FALSE", "TRUE", "=1/0", "", "=1+1", "item2"]);
  const before = runtime.read().state;
  const ascending = prepareRowSortPlan(input(runtime, 10, [{kind: "value", col: 0, order: "asc"}]), budget());
  expect(ascending.sourceRows).toEqual([1, 8, 0, 3, 9, 2, 4, 5, 6, 7]);
  expect(prepareRowSortPlan(input(runtime, 10, [{kind: "value", col: 0, order: "desc"}]), budget()).sourceRows).toEqual([0, 1, 8, 2, 3, 9, 5, 4, 6, 7]);
  expect(Object.isFrozen(ascending.sourceRows)).toBe(true);
  expect(runtime.read().state).toBe(before);
});

it("captures keys once and uses later keys only to break ties", async () => {
  const runtime = await fixture(["A", "B", "a", "A"]);
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [3, 9, 1, 1].map((value, row) => ({row, col: 1, input: String(value)}))});
  const limited = createCalculationBudget(resolveCalculationLimits({maxCellReads: 8}));
  expect(prepareRowSortPlan(input(runtime, 4, [{kind: "value", col: 0, order: "asc"}, {kind: "value", col: 1, order: "asc"}]), limited).sourceRows).toEqual([2, 3, 0, 1]);
});

it("sorts matching authored colors first and retains stable ties", async () => {
  const runtime = await fixture(["3", "2", "1", "0"]);
  await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [1, 3].map(row => ({row, col: 0, format: {bgColor: "#F00"}}))});
  const snapshot = runtime.snapshot();
  const plan = prepareRowSortPlan({...input(runtime, 4, [{kind: "color", col: 0, target: "bgColor", color: "#FF0000"}]),
    readEffectiveFormat: (row, col) => concreteEffectiveFormat(snapshot.format("sheet-1", {row, col}))}, budget());
  expect(plan.sourceRows).toEqual([1, 3, 0, 2]);
  expect(plan.keys).toEqual([{kind: "color", col: 0, target: "bgColor", color: "#ff0000"}]);
});

it("recognizes ordered plans and rejects invalid or over-budget requests without changes", async () => {
  const runtime = await fixture(["1", "2", "3"]), before = runtime.read().state;
  const request = input(runtime, 3, [{kind: "value", col: 0, order: "asc"}]);
  expect(prepareRowSortPlan(request, budget()).changed).toBe(false);
  expect(() => prepareRowSortPlan({...request, keys: []}, budget())).toThrow("Expected sort keys");
  expect(() => prepareRowSortPlan({...request, keys: [request.keys[0], request.keys[0]]}, budget())).toThrow("distinct");
  expect(() => prepareRowSortPlan({...request, range: {start: {row: -1, col: 0}, end: {row: 2, col: 0}}}, budget())).toThrow("inside");
  expect(() => prepareRowSortPlan({...request, keys: [{kind: "color", col: 0, target: "bgColor", color: "invalid"}]}, budget())).toThrow("color");
  expect(() => prepareRowSortPlan({...request, calculated: null, cells: request.cells}, createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 2})))).toThrow();
  expect(() => prepareRowSortPlan(request, createCalculationBudget(resolveCalculationLimits({maxDependencyEdges: 1})))).toThrow();
  expect(runtime.read().state).toBe(before);
});

it("requires candidate formula results instead of silently sorting formula inputs as blanks", async () => {
  const runtime = await fixture(["=2+3", "1"]);
  expect(() => prepareRowSortPlan({...input(runtime, 2, [{kind: "value", col: 0, order: "asc"}]), calculated: null}, budget())).toThrow("candidate formula result");
});

it("maps hidden body positions to themselves and sorts only visible rows 2, 4, 6", async () => {
  const runtime = await fixture(["K", "d", "c", "b", "a", "e"]);
  const request = {...input(runtime, 6, [{kind: "value", col: 0, order: "asc"}]),
    range: {start: {row: 1, col: 0}, end: {row: 5, col: 1}}, visibleRows: [1, 3, 5]};
  const plan = prepareRowSortPlan(request, createCalculationBudget(resolveCalculationLimits({maxCellReads: 3})));
  expect(plan.sourceRows).toEqual([3, 2, 1, 4, 5]); expect(plan.changed).toBe(true);
  const ordered = await fixture(["K", "b", "z", "d", "a", "e"]);
  const unchanged = prepareRowSortPlan({...request, cells: ordered.read().state.document.sheets["sheet-1"].cells,
    calculated: ordered.read().state.calculation.cells["sheet-1"]}, budget());
  expect(unchanged.sourceRows).toEqual([1, 2, 3, 4, 5]); expect(unchanged.changed).toBe(false);
});
