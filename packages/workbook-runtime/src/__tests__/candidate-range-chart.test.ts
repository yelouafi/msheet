import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readCandidateRangeChart } from "../read-candidate-range-chart";
import { selectChartRangeAxes } from "../features/chart-range-axes";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const sheetId = "sheet-1", limits = resolveCalculationLimits();
const budget = () => createCalculationBudget(limits);
const range = (r: number, c: number, er = r, ec = c) => ({start: {row: r, col: c}, end: {row: er, col: ec}});

it("reads split rows and columns without including cells in the gaps", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Category"}, {row: 0, col: 2, input: "Amount"},
    {row: 2, col: 0, input: "A"}, {row: 2, col: 2, input: "4"},
    {row: 4, col: 0, input: "B"}, {row: 4, col: 2, input: "=C3*2"},
    {row: 1, col: 2, input: "9999"}, {row: 2, col: 1, input: "7777"},
  ]});
  const source = {kind: "range" as const, orientation: "columns" as const, sheetId,
    areas: [range(0, 0), range(0, 2), range(2, 0), range(2, 2), range(4, 0), range(4, 2)]};
  const before = runtime.read();
  const result = readCandidateRangeChart(before.state, source, {}, limits, budget())!;
  expect(result.categories.map(c => c.text)).toEqual(["A", "B"]);
  expect(result.series[0]).toMatchObject({name: "Amount", sourceIndex: 0});
  expect(result.series[0].values.map(p => [p.row, p.col, p.numericValue])).toEqual([[2, 2, 4], [4, 2, 8]]);
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "10"}]});
  expect(readCandidateRangeChart(before.state, source, {}, limits, budget())!.series[0].values[1].numericValue).toBe(8);
  const transposed = readCandidateRangeChart(runtime.read().state, {...source, orientation: "rows"}, {}, limits, budget())!;
  expect(transposed.categories.map(c => c.text)).toEqual(["Amount"]);
  expect(transposed.series.map(s => [s.name, s.values[0].numericValue])).toEqual([["A", 10], ["B", 20]]);
});

it("normalizes overlapping membership and rejects a ragged union without filling its missing cells", () => {
  expect(selectChartRangeAxes({sheetId, areas: [range(0, 0, 2, 2), range(1, 1, 2, 2)]}, limits, budget()))
    .toEqual({sheetId, rows: [0, 1, 2], columns: [0, 1, 2]});
  expect(selectChartRangeAxes({sheetId, areas: [range(0, 0, 2, 0), range(0, 1)]}, limits, budget())).toBeNull();
  expect(selectChartRangeAxes({sheetId, range: range(0, 0, 2, 2)}, limits, budget()))
    .toEqual({sheetId, rows: [0, 1, 2], columns: [0, 1, 2]});
  expect(() => selectChartRangeAxes({sheetId, range: range(0, 0, 1_000_000_000, 1_000_000_000)}, limits, budget())).toThrow("maxArrayCells");
});

it("preflights worksheet bounds and retains source roles under visibility", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Category"}, {row: 0, col: 1, input: "Amount"},
    {row: 1, col: 0, input: "A"}, {row: 1, col: 1, input: "3"},
    {row: 2, col: 0, input: "B"}, {row: 2, col: 1, input: "5"},
  ]});
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 0, hidden: true}, {index: 1, hidden: true}]});
  const source = {kind: "range" as const, orientation: "columns" as const, sheetId, range: range(0, 0, 2, 1)};
  const state = runtime.read().state;
  const result = readCandidateRangeChart(state, source, {includeHiddenRows: false}, limits, budget())!;
  expect(result.series[0].name).toBe("Amount");
  expect(result.series[0].values.map(p => [p.index, p.numericValue])).toEqual([[1, 5]]);
  expect(() => readCandidateRangeChart(state, {...source, range: range(0, 0, 10, 1)}, {}, limits, budget())).toThrow("outside");
});
