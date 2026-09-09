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
  const job = createPivotComputationJob(source, {allocation: limit(5_000)});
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
  let reject = false;
  const options = {allocation: {reserveCells(_count: number) {if (reject) throw new Error("allocation limit");}}};
  const job = createPivotComputationJob(input(), options);
  options.allocation = limit(1_000_000);
  reject = true;
  expect(() => runPivotComputationJobWithOutput(job)).toThrow("allocation limit");
  const output = computePivotOutput(input(), options);
  expect(output).not.toHaveProperty("allocation");
  expect(output.definition).not.toHaveProperty("allocation");
});

it("bounds source capture before allocating a large sparse array", () => {
  const source = input();
  const records = new Array(100_000_000);
  expect(() => createPivotComputationJob({...source, records}, {allocation: limit(1_000)})).toThrow("allocation limit");
  expect(records.length).toBe(100_000_000);
  expect(() => createPivotComputationJob(source, {allocation: limit(0)})).toThrow("allocation limit");
});

it.each(["date", "numeric", "manual"] as const)("reserves %s grouping records during preparation", kind => {
  const source = input();
  const definition = {...source.definition,
    ...(kind === "date" ? {dateGroupings: [{fieldId: "row", levels: ["year"] as const}]} : {}),
    ...(kind === "numeric" ? {numericGroupings: [{fieldId: "row", start: numberBackend.fromNumber(0),
      end: numberBackend.fromNumber(10), step: numberBackend.fromNumber(1)}]} : {}),
    ...(kind === "manual" ? {manualGroupings: [{fieldId: "row", fieldName: "Groups",
      groups: [{id: "group", name: "Group", items: ["0", "1"]}]}]} : {}),
  };
  let preparing = false;
  const reservations: number[] = [];
  const job = createPivotComputationJob({...source, definition}, {allocation: {reserveCells(count) {
    if (preparing) {reservations.push(count); throw new Error("preparation limit");}
  }}});
  preparing = true;
  expect(() => job.runNext()).toThrow("preparation limit");
  expect(reservations).toEqual([(source.records.length + 1) * (source.fields.length + (kind === "date" ? 4 : 1) + 1)]);
  expect(job.getSnapshot()).toMatchObject({status: "failed", completedStageCount: 0});
  expect(job.getOutput()).toBeNull();
});

it("reserves distinct source members before aggregation", () => {
  let preparing = false;
  const reservations: number[] = [];
  const job = createPivotComputationJob(input(), {allocation: {reserveCells(count) {
    if (preparing) {reservations.push(count); throw new Error("member limit");}
  }}});
  preparing = true;
  expect(() => job.runNext()).toThrow("member limit");
  expect(reservations).toEqual([1]);
  expect(job.getSnapshot()).toMatchObject({status: "failed", completedStageCount: 0});
  expect(job.getOutput()).toBeNull();
});

it("shares the same cumulative allocation budget across computations", () => {
  let used = 0;
  computePivotOutput(input(), {allocation: {reserveCells(count) {used += count;}}});
  const allocation = limit(used);
  computePivotOutput(input(), {allocation});
  expect(() => computePivotOutput(input(), {allocation})).toThrow("allocation limit");
});
