import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readCandidateChartSource } from "../read-candidate-chart-source";
import { projectPivotChart } from "../features/project-pivot-chart";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const sheetId = "sheet-1", reportId = "sheet-2", pivotId = "pivot-1", limits = resolveCalculationLimits();
const source = {kind: "pivotTableResult" as const, pivotTableId: pivotId, orientation: "columns" as const};
async function fixture(refreshPolicy: "manual" | "onSourceChange" = "manual") {
  const runtime = new WorkbookRuntime({rows: 30, cols: 20}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Group"}, {row: 0, col: 1, input: "Amount"},
    {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "3"},
    {row: 2, col: 0, input: "West"}, {row: 2, col: 1, input: "7"},
  ]});
  expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: reportId, anchor: {row: 0, col: 0},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["group", "amount"], refreshPolicy},
    definition: {rowFieldIds: ["group"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]},
  })).status).toBe("committed");
  return runtime;
}
const read = (state: ReturnType<WorkbookRuntime["read"]>["state"]) => readCandidateChartSource(state, reportId, source, {}, limits, createCalculationBudget(limits));
const values = (state: ReturnType<WorkbookRuntime["read"]>["state"]) => read(state)!.series[0].values.map(p => p.numericValue);

it("reads retained manual Pivot results until refresh and preserves old snapshots", async () => {
  const runtime = await fixture(), before = runtime.read();
  expect(values(before.state)).toEqual([3, 7, 10]);
  const retained = before.state.calculation.pivots[pivotId];
  const semantic = projectPivotChart(retained.layout, retained.result.measures,
    member => typeof member.displayValue === "string" ? member.displayValue : "", createCalculationBudget(limits))!;
  expect(semantic.categories.map(category => category.text)).toEqual(["East", "West"]);
  expect(semantic.series[0].points.map(point => point.value)).toEqual([{kind: "number", value: 3}, {kind: "number", value: 7}]);
  expect(read(before.state)!.series[0].values).toHaveLength(3);
  expect(read(before.state)!.series[0].values.every(p => p.sheetId === reportId)).toBe(true);
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "30"}]});
  expect(values(runtime.read().state)).toEqual([3, 7, 10]);
  expect((await runtime.execute({kind: "pivot.refresh", pivotIds: [pivotId]})).status).toBe("committed");
  expect(values(runtime.read().state)).toEqual([30, 7, 37]);
  expect(values(before.state)).toEqual([3, 7, 10]);
});

it("follows report movement, automatic refresh, deletion and exact history", async () => {
  const runtime = await fixture("onSourceChange");
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "30"}]});
  expect(values(runtime.read().state)).toEqual([30, 7, 37]);
  expect((await runtime.execute({kind: "pivot.setPlacements", updates: [{pivotId, sheetId, anchor: {row: 8, col: 5}}]})).status).toBe("committed");
  const before = runtime.read();
  expect(read(before.state)!.series[0].values.map(p => [p.sheetId, p.row, p.col]))
    .toEqual([[sheetId, 9, 6], [sheetId, 10, 6], [sheetId, 11, 6]]);
  const removed = await runtime.execute({kind: "pivot.delete", pivotIds: [pivotId]});
  expect(removed.status).toBe("committed");
  expect(read(runtime.read().state)).toBeNull();
  if (removed.status !== "committed") throw new Error("Expected commit");
  await runtime.restore(removed.commit.history, "undo");
  expect(runtime.read().state).toBe(before.state);
  expect(values(runtime.read().state)).toEqual([30, 7, 37]);
});

it("dispatches range, table and scoped named sources through the same bounded root", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "table.create", sheetId, name: "Input", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  await runtime.execute({kind: "name.setRange", sheetId, name: "InputRange", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  for (const source of [
    {kind: "range" as const, sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}},
    {kind: "table" as const, tableId: "table-1"},
    {kind: "namedRange" as const, name: "InputRange"},
  ]) expect(readCandidateChartSource(runtime.read().state, sheetId, {...source, orientation: "columns"}, {}, limits,
    createCalculationBudget(limits))!.series[0].values.map(p => p.numericValue)).toEqual([3, 7]);
  const small = resolveCalculationLimits({maxMaterializedCells: 1}), before = runtime.read();
  expect(() => readCandidateChartSource(before.state, reportId, source, {}, small, createCalculationBudget(small))).toThrow("Calculation limit");
  expect(runtime.read()).toBe(before);
});
