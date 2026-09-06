import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { readCandidateTableChart } from "../read-candidate-table-chart";
import { assembleIndexedChartSeries } from "../features/assemble-indexed-chart-series";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const sheetId = "sheet-1", tableId = "table-1", limits = resolveCalculationLimits();
const source = {kind: "table" as const, tableId, orientation: "columns" as const};
async function fixture(hasHeaders = true) {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10, formulaFunctionPacks: [aggregates]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Name"}, {row: 0, col: 1, input: "Amount"}, {row: 0, col: 2, input: "Double"},
    {row: 1, col: 0, input: "A"}, {row: 1, col: 1, input: "3"}, {row: 1, col: 2, input: "=B2*2"},
    {row: 2, col: 0, input: "B"}, {row: 2, col: 1, input: "5"}, {row: 2, col: 2, input: "=B3*2"},
  ]});
  expect((await runtime.execute({kind: "table.create", sheetId, name: "Sales", hasHeaders,
    start: {row: hasHeaders ? 0 : 1, col: 0}, end: {row: 2, col: 2}})).status).toBe("committed");
  return runtime;
}
const read = (runtime: WorkbookRuntime, extra = {}) => readCandidateTableChart(runtime.read().state, {...source, ...extra}, {}, limits, createCalculationBudget(limits));

it("resolves table identities in requested order with repetitions and retained calculated values", async () => {
  const runtime = await fixture(), before = runtime.read();
  const ids = before.state.document.tables[tableId].columns.map(c => c.id);
  const spec = {...source, columnIds: [ids[0], ids[2], ids[1], ids[2]]};
  const result = readCandidateTableChart(before.state, spec, {}, limits, createCalculationBudget(limits))!;
  expect(result.series.map(s => [s.name, s.values.map(p => p.numericValue)]))
    .toEqual([["Double", [6, 10]], ["Amount", [3, 5]], ["Double 2", [6, 10]]]);
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "20"}]});
  expect(read(runtime)!.series[0].values[0].numericValue).toBe(20);
  expect(readCandidateTableChart(before.state, spec, {}, limits, createCalculationBudget(limits))!.series[0].values[0].numericValue).toBe(6);
});

it("excludes totals by default and reads calculated totals when requested", async () => {
  const runtime = await fixture(), columnId = runtime.read().state.document.tables[tableId].columns[1].id;
  expect((await runtime.execute({kind: "table.setColumnTotal", tableId, columnId, total: {kind: "aggregate", function: "sum"}})).status).toBe("committed");
  expect((await runtime.execute({kind: "table.setTotalsVisible", tableId, visible: true})).status).toBe("committed");
  expect(read(runtime)!.series[0].values.map(p => p.numericValue)).toEqual([3, 5]);
  expect(read(runtime, {includeTotals: true})!.series[0].values.map(p => p.numericValue)).toEqual([3, 5, 8]);
  const headerless = await fixture(false);
  expect(read(headerless)!.series[0].values.map(p => p.numericValue)).toEqual([3, 5]);
  expect(read(headerless)!.categories.map(c => c.text)).toEqual(["A", "B"]);
});

it("returns unresolved for missing identities and obeys the shared operation budget", async () => {
  const runtime = await fixture(), before = runtime.read();
  expect(read(runtime, {tableId: "constructor"})).toBeNull();
  expect(read(runtime, {columnIds: [before.state.document.tables[tableId].columns[0].id, "missing"]})).toBeNull();
  expect(read(runtime, {columnIds: []})).toBeNull();
  const small = resolveCalculationLimits({maxCellReads: 8});
  expect(() => readCandidateTableChart(before.state, source, {}, small, createCalculationBudget(small))).toThrow("Calculation limit");
  expect(runtime.read()).toBe(before);
});

it("retains explicit header roles when the header worksheet row is hidden", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 0, hidden: true}, {index: 2, hidden: true}]});
  const result = readCandidateTableChart(runtime.read().state, source, {includeHiddenRows: false}, limits, createCalculationBudget(limits))!;
  expect(result.series.map(s => [s.name, s.values.map(p => p.numericValue)])).toEqual([["Amount", [3]], ["Double", [6]]]);
  expect(result.categories.map(c => c.text)).toEqual(["A"]);
  const transposed = readCandidateTableChart(runtime.read().state, {...source, orientation: "rows"},
    {includeHiddenRows: false}, limits, createCalculationBudget(limits))!;
  expect(transposed.categories.map(c => c.text)).toEqual(["Amount", "Double"]);
  expect(transposed.series.map(s => [s.name, s.values.map(p => p.numericValue)])).toEqual([["A", [3, 6]]]);
});

it("keeps series identity and label roles when preceding source axes are hidden", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 0, hidden: true}, {index: 1, hidden: true}]});
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]});
  const result = readCandidateTableChart(runtime.read().state, source,
    {includeHiddenRows: false, includeHiddenColumns: false}, limits, createCalculationBudget(limits))!;
  expect(result.categories.map(c => c.text)).toEqual(["B"]);
  expect(result.series.map(s => [s.sourceIndex, s.name, s.values.map(p => [p.index, p.numericValue])]))
    .toEqual([[1, "Double", [[1, 10]]]]);
  const indexed = assembleIndexedChartSeries(result, {sourceIndex: 1, name: "Selected"}, 0, "line", {}, undefined, createCalculationBudget(limits))!;
  expect(indexed.points.map(p => [p.index, p.y.numericValue])).toEqual([[1, 10]]);
  expect(indexed).toMatchObject({sourceIndex: 1, presentationIndex: 0, name: "Selected"});
  const transposed = readCandidateTableChart(runtime.read().state, {...source, orientation: "rows"},
    {includeHiddenRows: false, includeHiddenColumns: false}, limits, createCalculationBudget(limits))!;
  expect(transposed.categories.map(c => c.text)).toEqual(["Double"]);
  expect(transposed.series.map(s => [s.sourceIndex, s.name, s.values.map(p => [p.index, p.numericValue])]))
    .toEqual([[1, "B", [[1, 10]]]]);
});
