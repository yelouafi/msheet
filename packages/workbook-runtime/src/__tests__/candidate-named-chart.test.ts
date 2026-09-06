import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readCandidateNamedChart } from "../read-candidate-named-chart";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const sheetId = "sheet-1", otherId = "sheet-2", limits = resolveCalculationLimits();
const budget = () => createCalculationBudget(limits);
const source = {kind: "namedRange" as const, name: "ChartData", orientation: "columns" as const};
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Other"});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Category"}, {row: 0, col: 1, input: "Amount"},
    {row: 1, col: 0, input: "First"}, {row: 1, col: 1, input: "3"}, {row: 2, col: 1, input: "9999"}]});
  await runtime.execute({kind: "cells.write", sheetId: otherId, writes: [{row: 4, col: 2, input: "Second"}, {row: 4, col: 3, input: "=Sheet1!B2*2"}]});
  expect((await runtime.execute({kind: "name.setFormula", sheetId, name: source.name, baseCell: {row: 0, col: 0},
    refersTo: "=(Sheet1!$A$1:$B$2,Other!$C$5:$D$5,Sheet1!$A$2:$B$2)"})).status).toBe("committed");
  return runtime;
}

it("retains named area order, repeated samples and cross-sheet calculated provenance", async () => {
  const runtime = await fixture(), before = runtime.read();
  const result = readCandidateNamedChart(before.state, sheetId, source, {}, limits, budget())!;
  expect(result.categories.map(c => c.text)).toEqual(["First", "Second", "First"]);
  expect(result.series[0].values.map(p => [p.index, p.sheetId, p.row, p.col, p.numericValue]))
    .toEqual([[0, sheetId, 1, 1, 3], [1, otherId, 4, 3, 6], [2, sheetId, 1, 1, 3]]);
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "10"}]});
  expect(readCandidateNamedChart(before.state, sheetId, source, {}, limits, budget())!.series[0].values[1].numericValue).toBe(6);
  expect(readCandidateNamedChart(runtime.read().state, sheetId, source, {}, limits, budget())!.series[0].values[1].numericValue).toBe(20);
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: otherId, axis: "row", writes: [{index: 4, hidden: true}]});
  expect(readCandidateNamedChart(runtime.read().state, sheetId, source, {includeHiddenRows: false}, limits, budget())!.series[0].values.map(p => p.index)).toEqual([0, 2]);
});

it("concatenates row-oriented blocks horizontally without losing repeated categories", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "name.setFormula", sheetId, name: source.name, baseCell: {row: 0, col: 0},
    refersTo: "=(Sheet1!$A$1:$B$2,Sheet1!$B$1:$B$2)"});
  const result = readCandidateNamedChart(runtime.read().state, sheetId, {...source, orientation: "rows"}, {}, limits, budget())!;
  expect(result.categories.map(c => c.text)).toEqual(["Amount", "Amount"]);
  expect(result.series[0].name).toBe("First");
  expect(result.series[0].values.map(p => [p.col, p.numericValue])).toEqual([[1, 3], [1, 3]]);
});

it("honors worksheet scope and leaves computed or relative names unresolved", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "name.setRange", sheetId, name: source.name, start: {row: 0, col: 0}, end: {row: 1, col: 1},
    scope: {kind: "worksheet", sheetId: otherId}});
  expect(readCandidateNamedChart(runtime.read().state, otherId, source, {}, limits, budget())!.series[0].values).toHaveLength(1);
  expect(readCandidateNamedChart(runtime.read().state, sheetId, source, {}, limits, budget())!.series[0].values).toHaveLength(3);
  for (const refersTo of ["=1+2", "=A1"]) {
    await runtime.execute({kind: "name.setFormula", sheetId, name: source.name, baseCell: {row: 0, col: 0}, refersTo});
    expect(readCandidateNamedChart(runtime.read().state, sheetId, source, {}, limits, budget())).toBeNull();
  }
  const small = resolveCalculationLimits({maxExpressionSteps: 1});
  expect(() => readCandidateNamedChart(runtime.read().state, sheetId, source, {}, small, createCalculationBudget(small))).toThrow("Calculation limit");
});

it("bounds sparse matrix size before materializing unequal named blocks", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "name.setFormula", sheetId, name: source.name, baseCell: {row: 0, col: 0},
    refersTo: "=(Sheet1!$A$1:$J$1,Sheet1!$A$1:$A$10)"});
  const small = resolveCalculationLimits({maxArrayCells: 30});
  expect(() => readCandidateNamedChart(runtime.read().state, sheetId, source, {}, small, createCalculationBudget(small))).toThrow("maxArrayCells");
});
