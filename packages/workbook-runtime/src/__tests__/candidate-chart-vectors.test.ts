import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readCandidateChartVectors } from "../read-candidate-chart-vectors";
import { readCandidateExplicitChartSeries } from "../read-candidate-explicit-chart-series";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { ChartDataOptions } from "@msheet/core/types";
const sheetId = "sheet-1", limits = resolveCalculationLimits();
const reference = {sheetId, range: {start: {row: 1, col: 0}, end: {row: 4, col: 0}}};
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"},
    ...[1, 2, 3, 4].map(row => ({row, col: 0, input: String(row)}))]});
  return runtime;
}
const read = (state: ReturnType<WorkbookRuntime["read"]>["state"], options: ChartDataOptions = {}) =>
  readCandidateChartVectors(state, [reference], options, limits, createCalculationBudget(limits))[0].map(point => point.index);

it("reads settled filters and manual/outline visibility from one retained version", async () => {
  const runtime = await fixture();
  expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId},
    range: {start: {row: 0, col: 0}, end: {row: 4, col: 0}}, criteria: {0: {type: "oneOf", values: [2, 3, 4]}}})).status).toBe("committed");
  expect((await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden: true}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "outline.create", sheetId, axis: "row", start: 3, end: 3, collapsed: true})).status).toBe("committed");
  const before = runtime.read();
  expect(read(before.state)).toEqual([0, 1, 2, 3]);
  expect(read(before.state, {includeFilteredRows: false})).toEqual([1, 2, 3]);
  expect(read(before.state, {includeHiddenRows: false})).toEqual([0, 3]);
  expect(read(before.state, {includeFilteredRows: false, includeHiddenRows: false})).toEqual([3]);
  await runtime.execute({kind: "outline.setCollapsed", sheetId, axis: "row", groupId: "outline-1", collapsed: false});
  expect(read(runtime.read().state, {includeHiddenRows: false})).toEqual([0, 2, 3]);
  expect(read(before.state, {includeHiddenRows: false})).toEqual([0, 3]);
});

it("applies column outlines and manual column visibility independently of row flags", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "outline.create", sheetId, axis: "column", start: 0, end: 0, collapsed: true});
  expect(read(runtime.read().state, {includeHiddenColumns: false})).toEqual([]);
  expect(read(runtime.read().state, {includeHiddenRows: false})).toEqual([0, 1, 2, 3]);
  await runtime.execute({kind: "outline.setCollapsed", sheetId, axis: "column", groupId: "outline-1", collapsed: false});
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 0, hidden: true}]});
  expect(read(runtime.read().state, {includeHiddenColumns: false})).toEqual([]);
});

it("shares one budget across dense reading, vector construction, and visibility", async () => {
  const runtime = await fixture(), before = runtime.read(), small = resolveCalculationLimits({maxCellReads: 10});
  expect(() => readCandidateChartVectors(before.state, [reference], {}, small, createCalculationBudget(small))).toThrow("Calculation limit");
  expect(runtime.read()).toBe(before);
  expect(read(before.state)).toEqual([0, 1, 2, 3]);
});

it("assembles an explicit scatter series with cell label and paired filtered positions", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: " Label "},
    {row: 1, col: 1, input: "10"}, {row: 2, col: 1, input: "20"}, {row: 3, col: 1, input: "30"}]});
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden: true}]});
  const spec = {valuesSource: reference, xValuesSource: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 3, col: 1}}},
    nameSource: {sheetId, cell: {row: 0, col: 2}}};
  const before = runtime.read();
  const series = readCandidateExplicitChartSeries(before.state, spec, 0, "scatter", {includeHiddenRows: false}, limits, createCalculationBudget(limits));
  expect(series.name).toBe("Label");
  expect(series.points.map(point => [point.index, point.y.numericValue, point.x?.numericValue])).toEqual([[0, 1, 10], [2, 3, 30]]);
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "Changed"}]});
  expect(readCandidateExplicitChartSeries(before.state, spec, 0, "scatter", {}, limits, createCalculationBudget(limits)).name).toBe("Label");
});

it("rejects source-index routing before reading an explicit fallback range", async () => {
  const runtime = await fixture(), before = runtime.read();
  for (const sourceIndex of [0, 2]) {
    const spec = {sourceIndex, valuesSource: {...reference, sheetId: "missing"}};
    expect(() => readCandidateExplicitChartSeries(before.state,
      // @ts-expect-error Source-index specs must be routed to the source-generated reader.
      spec, 0, "line", {}, limits, createCalculationBudget(limits)))
      .toThrow("Indexed chart series require a source-generated series read.");
  }
  expect(runtime.read()).toBe(before);
});

it("reports a missing label worksheet and lets an explicit name bypass the label", async () => {
  const runtime = await fixture(), state = runtime.read().state;
  for (const missingId of ["missing", "__proto__", "constructor"]) {
    const spec = {valuesSource: reference, nameSource: {sheetId: missingId, cell: {row: 0, col: 0}}};
    expect(() => readCandidateExplicitChartSeries(state, spec, 0, "line", {}, limits, createCalculationBudget(limits)))
      .toThrow("Chart name worksheet does not exist.");
    expect(readCandidateExplicitChartSeries(state, {...spec, name: ""}, 0, "line", {}, limits, createCalculationBudget(limits)).name)
      .toBe("");
  }
});
