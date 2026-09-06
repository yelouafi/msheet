import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readCandidateIndexedChartSeries } from "../read-candidate-indexed-chart-series";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const sheetId = "sheet-1", otherId = "sheet-2", limits = resolveCalculationLimits();
const range = (sheetId: string, col: number, end = 3) => ({sheetId, range: {start: {row: 1, col}, end: {row: end, col}}});
const source = {kind: "range" as const, sheetId, orientation: "columns" as const, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}};
const spec = {sourceIndex: 0, valuesSource: range("missing", 0), xValuesSource: range(otherId, 0), bubbleSizeSource: range(otherId, 1),
  nameSource: {sheetId: otherId, cell: {row: 0, col: 0}}};
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Other"});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Category"}, {row: 0, col: 1, input: "Amount"},
    ...[1, 2, 3].flatMap(row => [{row, col: 0, input: `R${row}`}, {row, col: 1, input: String(row * 10)}])]});
  await runtime.execute({kind: "cells.write", sheetId: otherId, writes: [{row: 0, col: 0, input: "Selected"},
    ...[1, 2, 3].flatMap(row => [{row, col: 0, input: String(row)}, {row, col: 1, input: String(row * 100)}])]});
  return runtime;
}
const read = (state: ReturnType<WorkbookRuntime["read"]>["state"], options = {}, input = spec) =>
  readCandidateIndexedChartSeries(state, sheetId, source, input, 2, "bubble", options, limits, createCalculationBudget(limits));

it("composes Y and auxiliary visibility using original lengths and positions", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]});
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: otherId, axis: "row", writes: [{index: 2, hidden: true}]});
  const result = read(runtime.read().state, {includeHiddenRows: false})!;
  expect(result).toMatchObject({sourceIndex: 0, presentationIndex: 2, name: "Selected"});
  expect(result.points.map(p => [p.index, p.y.numericValue, p.x?.numericValue, p.bubbleSize?.numericValue]))
    .toEqual([[2, 30, 3, 300]]);
  expect(read(runtime.read().state)!.points).toHaveLength(3);
});

it("keeps captured names and values, handles unequal vectors, and never reads a fallback range", async () => {
  const runtime = await fixture(), before = runtime.read();
  const short = {...spec, xValuesSource: range(otherId, 0, 2)};
  expect(read(before.state, {}, short)!.points.map(p => p.index)).toEqual([0, 1]);
  await runtime.execute({kind: "cells.write", sheetId: otherId, writes: [{row: 0, col: 0, input: "Changed"}, {row: 1, col: 0, input: "99"}]});
  expect(read(before.state)!.name).toBe("Selected");
  expect(read(before.state)!.points[0].x?.numericValue).toBe(1);
  expect(read(runtime.read().state)!.points[0].x?.numericValue).toBe(99);
  expect(read(runtime.read().state, {}, {...spec, sourceIndex: 8})).toBeNull();
});

it("does not publish or reset its resource budget across source and auxiliary reads", async () => {
  const runtime = await fixture(), before = runtime.read(), small = resolveCalculationLimits({maxCellReads: 25});
  expect(() => readCandidateIndexedChartSeries(before.state, sheetId, source, spec, 0, "scatter", {}, small, createCalculationBudget(small))).toThrow("Calculation limit");
  expect(runtime.read()).toBe(before);
  expect(read(before.state)!.points).toHaveLength(3);
});
