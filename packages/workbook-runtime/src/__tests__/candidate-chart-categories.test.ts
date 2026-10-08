import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readCandidateChartCategories } from "../read-candidate-chart-categories";
import { readCandidateChartSource } from "../read-candidate-chart-source";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const sheetId = "sheet-1", limits = resolveCalculationLimits(), budget = () => createCalculationBudget(limits);
const reference = {sheetId, range: {start: {row: 1, col: 0}, end: {row: 5, col: 0}}};

it("keeps original category identities and fallback numbers after filtering", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: " First "}, {row: 3, col: 0, input: "TRUE"},
    {row: 4, col: 0, input: "=3*4"}]});
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}, {index: 3, hidden: true}]});
  const before = runtime.read();
  const result = readCandidateChartCategories(before.state, reference, {includeHiddenRows: false}, limits, budget());
  expect(result.map(c => [c.index, c.text, c.source?.row])).toEqual([[1, "2", 2], [3, "12", 4], [4, "5", 5]]);
  const all = readCandidateChartCategories(before.state, reference, {}, limits, budget());
  expect(all.map(c => c.text)).toEqual(["First", "2", "TRUE", "12", "5"]);
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 4, col: 0, input: "99"}]});
  expect(readCandidateChartCategories(before.state, reference, {}, limits, budget())[3].text).toBe("12");
  expect(Object.isFrozen(result[1].source?.cell)).toBe(true);
});

it("retains category indices in source matrix projections too", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Labels"}, {row: 0, col: 1, input: "Values"},
    {row: 1, col: 0, input: "A"}, {row: 1, col: 1, input: "1"}, {row: 2, col: 0, input: "B"}, {row: 2, col: 1, input: "2"}]});
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]});
  const source = {kind: "range" as const, orientation: "columns" as const, sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}};
  const result = readCandidateChartSource(runtime.read().state, sheetId, source, {includeHiddenRows: false}, limits, budget())!;
  expect(result.categories.map(c => [c.index, c.text])).toEqual([[1, "B"]]);
  expect(result.series[0].values.map(p => p.index)).toEqual([1]);
});

it("shares resource accounting across category reads and label materialization", () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {}), small = resolveCalculationLimits({maxExpressionSteps: 1});
  expect(() => readCandidateChartCategories(runtime.read().state, reference, {}, small, createCalculationBudget(small))).toThrow("Calculation limit");
});
