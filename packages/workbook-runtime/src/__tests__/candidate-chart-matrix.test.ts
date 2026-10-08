import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readCandidateChartMatrix } from "../read-candidate-chart-matrix";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { ChartDataOptions } from "@msheet/core/types";
const sheetId = "sheet-1", limits = resolveCalculationLimits();
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Category"}, {row: 0, col: 2, input: "Amount"}, {row: 0, col: 4, input: "Double"},
    ...[1, 3, 5].flatMap(row => [{row, col: 0, input: `R${row}`}, {row, col: 2, input: String(row)}, {row, col: 4, input: `=C${row + 1}*2`}]),
    {row: 2, col: 2, input: "9999"},
  ]})).status).toBe("committed");
  return runtime;
}
const selection = {sheetId, rows: [0, 1, 3, 5], columns: [0, 4, 2, 2]};
const read = (runtime: WorkbookRuntime, options: ChartDataOptions = {}) =>
  readCandidateChartMatrix(runtime.read().state, selection, "columns", undefined, options, limits, createCalculationBudget(limits));

it("reads ordered disjoint and repeated axes with calculated values from a retained version", async () => {
  const runtime = await fixture(), before = runtime.read();
  const result = read(runtime)!;
  expect(result.categories.map(c => c.text)).toEqual(["R1", "R3", "R5"]);
  expect(result.series.map(s => [s.name, s.values.map(p => p.numericValue)]))
    .toEqual([["Double", [2, 6, 10]], ["Amount", [1, 3, 5]], ["Amount 2", [1, 3, 5]]]);
  expect(result.series[0].values.map(p => [p.row, p.col])).toEqual([[1, 4], [3, 4], [5, 4]]);
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 2, input: "100"}]});
  expect(read(runtime)!.series[0].values[0].numericValue).toBe(200);
  expect(readCandidateChartMatrix(before.state, selection, "columns", undefined, {}, limits, createCalculationBudget(limits))!.series[0].values[0].numericValue).toBe(2);
  expect(Object.isFrozen(result.series[0].values[0].cell)).toBe(true);
});

it("composes settled filters, hidden axes, and collapsed outlines before layout", async () => {
  const runtime = await fixture();
  expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId},
    range: {start: {row: 0, col: 0}, end: {row: 5, col: 4}}, criteria: {2: {type: "oneOf", values: [3, 5]}}})).status).toBe("committed");
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 3, hidden: true}]});
  await runtime.execute({kind: "outline.create", sheetId, axis: "column", start: 4, end: 4, collapsed: true});
  expect(read(runtime)!.series).toHaveLength(3);
  const filtered = read(runtime, {includeFilteredRows: false, includeHiddenRows: false, includeHiddenColumns: false})!;
  expect(filtered.categories.map(c => c.text)).toEqual(["R5"]);
  expect(filtered.series.map(s => s.values.map(p => p.numericValue))).toEqual([[5], [5]]);
  await runtime.execute({kind: "outline.create", sheetId, axis: "row", start: 5, end: 5, collapsed: true});
  expect(readCandidateChartMatrix(runtime.read().state, selection, "columns", true,
    {includeFilteredRows: false, includeHiddenRows: false}, limits, createCalculationBudget(limits))).toBeNull();
});

it("preflights coordinates and shares the read budget through assembly", async () => {
  const runtime = await fixture(), before = runtime.read();
  expect(() => readCandidateChartMatrix(before.state, {...selection, rows: [0, 10]}, "columns", undefined, {}, limits, createCalculationBudget(limits))).toThrow("outside");
  for (const override of [{maxArrayCells: 10}, {maxCellReads: 15}, {maxExpressionSteps: 2}]) {
    const small = resolveCalculationLimits(override);
    expect(() => readCandidateChartMatrix(before.state, selection, "columns", undefined, {}, small, createCalculationBudget(small))).toThrow("Calculation limit");
  }
  expect(runtime.read()).toBe(before);
  expect(read(runtime)!.series[0].values).toHaveLength(3);
});
