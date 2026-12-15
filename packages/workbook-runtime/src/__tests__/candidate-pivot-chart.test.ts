import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readCandidatePivotChart } from "../read-candidate-pivot-chart";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const sheetId = "sheet-1", reportId = "sheet-2", pivotId = "pivot-1", limits = resolveCalculationLimits();
const read = (runtime: WorkbookRuntime) => readCandidatePivotChart(runtime.read().state, pivotId, createCalculationBudget(limits));
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  const rows = [["Region", "Product", "Amount"], ["East", "Apples", "10"], ["East", "Pears", "20"], ["West", "Apples", "5"]];
  await runtime.execute({kind: "cells.write", sheetId, writes: rows.flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: reportId, anchor: {row: 2, col: 1},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, fieldIds: ["region", "product", "amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: ["product"], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]},
  })).status).toBe("committed");
  return runtime;
}

it("reads semantic categories and values from retained results without report totals", async () => {
  const runtime = await fixture(), result = read(runtime)!;
  expect(result.categories.map(c => c.text)).toEqual(["East", "West"]);
  expect(result.series.map(s => [s.name, s.points.map(p => p.numericValue)])).toEqual([["Apples", [10, 5]], ["Pears", [20, null]]]);
  expect(result.series.every(s => s.semanticKey.length > 0)).toBe(true);
  expect(result.series[0].points).toHaveLength(2);
  expect(result.series[0].points.every(p => p.cell?.sheetId === reportId)).toBe(true);
  expect(Object.isFrozen(result.series[0].points[0].cell)).toBe(true);
});

it("retains values and semantic keys until manual refresh, with old-version reads intact", async () => {
  const runtime = await fixture(), before = runtime.read(), original = read(runtime)!;
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 2, input: "100"}]});
  expect(read(runtime)!.series[0].points[0].numericValue).toBe(10);
  expect((await runtime.execute({kind: "pivot.refresh", pivotIds: [pivotId]})).status).toBe("committed");
  const refreshed = read(runtime)!;
  expect(refreshed.series[0].points[0].numericValue).toBe(100);
  expect(refreshed.series.map(s => s.semanticKey)).toEqual(original.series.map(s => s.semanticKey));
  expect(refreshed.resultRevision).toBeGreaterThan(original.resultRevision);
  expect(readCandidatePivotChart(before.state, pivotId, createCalculationBudget(limits))).toEqual(original);
});

it("follows report placement and exact deletion history", async () => {
  const runtime = await fixture(), original = read(runtime)!;
  expect((await runtime.execute({kind: "pivot.setPlacements", updates: [{pivotId, sheetId, anchor: {row: 8, col: 4}}]})).status).toBe("committed");
  const moved = read(runtime)!, before = runtime.read();
  expect(moved.series.map(s => s.semanticKey)).toEqual(original.series.map(s => s.semanticKey));
  expect(moved.series[0].points[0].cell).toEqual({sheetId, row: original.series[0].points[0].cell!.row + 6, col: original.series[0].points[0].cell!.col + 3});
  const deleted = await runtime.execute({kind: "pivot.delete", pivotIds: [pivotId]});
  expect(read(runtime)).toBeNull();
  if (deleted.status !== "committed") throw new Error("Expected deletion");
  await runtime.restore(deleted.commit.history, "undo");
  expect(runtime.read().state).toBe(before.state);
  expect(read(runtime)).toEqual(moved);
});

it("returns missing owners safely and shares limits through label/projection work", async () => {
  const runtime = await fixture(), before = runtime.read(), small = resolveCalculationLimits({maxCellReads: 2});
  expect(readCandidatePivotChart(before.state, "constructor", createCalculationBudget(limits))).toBeNull();
  expect(() => readCandidatePivotChart(before.state, pivotId, createCalculationBudget(small))).toThrow("Calculation limit");
  expect(runtime.read()).toBe(before);
});

it("formats member labels with the retained source field display format", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Category"}, {row: 0, col: 1, input: "Amount"},
    {row: 1, col: 0, input: "1234.5"}, {row: 1, col: 1, input: "7"}]});
  await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {displayFormat: "0.00"}}]});
  expect((await runtime.execute({kind: "pivot.create", name: "Formatted", sheetId: reportId, anchor: {row: 0, col: 0},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, fieldIds: ["category", "amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["category"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]},
  })).status).toBe("committed");
  expect(read(runtime)!.categories.map(c => c.text)).toEqual(["1234.50"]);
  await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {displayFormat: "0.0"}}]});
  expect(read(runtime)!.categories.map(c => c.text)).toEqual(["1234.50"]);
});

it("keeps a saved presentation attached to the same member after refresh changes its index", async () => {
  const runtime = await fixture(), original = read(runtime)!;
  const key = original.series.find(series => series.name === "Pears")!.semanticKey;
  const presentation = {series: [{semanticKey: key, name: "Highlighted", color: "#123456"}]};
  const styled = () => readCandidatePivotChart(runtime.read().state, pivotId, createCalculationBudget(limits), presentation)!;
  expect(styled().series.find(series => series.semanticKey === key)).toMatchObject({sourceIndex: 1, presentationIndex: 0, name: "Highlighted", color: "#123456"});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "Pears"}, {row: 3, col: 1, input: "Pears"}]});
  await runtime.execute({kind: "pivot.refresh", pivotIds: [pivotId]});
  expect(styled().series).toHaveLength(1);
  expect(styled().series[0]).toMatchObject({sourceIndex: 0, semanticKey: key, presentationIndex: 0, name: "Highlighted", color: "#123456"});
});

it("excludes hidden report categories and series without changing their identities", async () => {
  const runtime = await fixture(), original = read(runtime)!;
  const first = original.series[0].points[0].cell!;
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: reportId, axis: "row", writes: [{index: first.row, hidden: true}]});
  const filtered = () => readCandidatePivotChart(runtime.read().state, pivotId, createCalculationBudget(limits),
    {dataOptions: {includeHiddenRows: false, includeHiddenColumns: false}})!;
  expect(filtered().categories.map(c => [c.index, c.text])).toEqual([[1, "West"]]);
  expect(filtered().series[0].points.map(p => p.index)).toEqual([1]);
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: reportId, axis: "row", writes: [{index: first.row, hidden: false}]});
  await runtime.execute({kind: "outline.create", sheetId: reportId, axis: "column", start: first.col, end: first.col, collapsed: true});
  expect(filtered().series.map(s => [s.sourceIndex, s.name])).toEqual([[1, "Pears"]]);
  expect(filtered().categories.map(c => c.text)).toEqual(["East", "West"]);
  expect(read(runtime)!.series).toHaveLength(2);
});
