import { expect, it } from "vitest";
import { numberBackend } from "@msheet/core/numeric";
import { computePivotOutput, computePivotTabularLayout, createPivotComputationJob, runPivotComputationJobWithOutput, type ComputePivotResultInput } from "../index";

function input(size = 2): ComputePivotResultInput {
  return {fields: [{id: "row", name: "Row"}, {id: "column", name: "Column"}, {id: "value", name: "Value"}],
    records: Array.from({length: size}, (_, i) => ({row: String(i), column: String(i), value: numberBackend.fromNumber(1)})),
    definition: {rowFieldIds: ["row"], columnFieldIds: ["column"], filters: [], measures: [{id: "sum", sourceFieldId: "value", caption: "Sum", summarizeBy: "sum"}]}};
}
function limit(cells: number) {
  let remaining = cells;
  return {reserveCells(count: number) {if (count > remaining) throw new Error("allocation limit"); remaining -= count;}};
}

it("stops row/column expansion without exposing a partial job result", () => {
  const source = input(100);
  const job = createPivotComputationJob(source, {allocation: limit(500)});
  expect(() => runPivotComputationJobWithOutput(job)).toThrow("allocation limit");
  expect(job.getSnapshot().status).toBe("failed");
  expect(job.getResult()).toBeNull();
  expect(job.getOutput()).toBeNull();
  expect(source.records).toHaveLength(100);
});

it("reserves layout cells before constructing the grid", () => {
  const output = computePivotOutput(input());
  const layout = computePivotTabularLayout(output);
  const reservations: number[] = [];
  expect(() => computePivotTabularLayout({...output, allocation: {reserveCells(count) {reservations.push(count); throw new Error("stop before allocation");}}})).toThrow("stop before allocation");
  expect(reservations).toEqual([layout.width * layout.height]);
  expect(computePivotTabularLayout(output)).toEqual(layout);
});

it("captures the accounting callback at job creation and keeps it out of output data", () => {
  const options = {allocation: limit(0)};
  const job = createPivotComputationJob(input(), options);
  options.allocation = limit(1_000_000);
  expect(() => runPivotComputationJobWithOutput(job)).toThrow("allocation limit");
  const output = computePivotOutput(input(), options);
  expect(output).not.toHaveProperty("allocation");
  expect(output.definition).not.toHaveProperty("allocation");
});

it("shares the same cumulative allocation budget across computations", () => {
  let used = 0;
  computePivotOutput(input(), {allocation: {reserveCells(count) {used += count;}}});
  const allocation = limit(used);
  computePivotOutput(input(), {allocation});
  expect(() => computePivotOutput(input(), {allocation})).toThrow("allocation limit");
});
