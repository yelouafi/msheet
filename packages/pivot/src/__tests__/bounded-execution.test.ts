import {expect, it} from "vitest";
import {ErrorType, SpreadsheetError} from "@msheet/core/errors";
import {numberBackend} from "@msheet/core/numeric";
import {computePivotOutput, createPivotComputationTransportRequest, executePivotComputationTransportRequest,
  restorePivotComputationTransportOutput, synchronousPivotComputationExecutor, PivotAllocationLimitError,
  type ComputePivotResultInput, type PivotComputationTransportDatasetCache} from "../index";

function fixture(): ComputePivotResultInput {
  return {fields: [{id: "group", name: "Group"}, {id: "value", name: "Value"}],
    records: [{group: "East", value: numberBackend.fromNumber(2)}, {group: "East", value: numberBackend.fromNumber(3)}],
    definition: {rowFieldIds: ["group"], columnFieldIds: [], filters: [],
      measures: [{id: "sum", sourceFieldId: "value", caption: "Sum", summarizeBy: "sum"}]}};
}

it("owns synchronous executor input immediately and reports all reserved cells", async () => {
  const input = fixture(), expected = computePivotOutput(input);
  let used = 0;
  computePivotOutput(input, {allocation: {reserveCells(count) {used += count;}}});
  const execution = synchronousPivotComputationExecutor.execute(input, {allocationLimit: used});
  (input.records[0] as Record<string, unknown>).value = numberBackend.fromNumber(100);
  expect(await execution.result).toEqual(expected);
  expect(execution.allocatedCells).toBe(used);
  const limited = synchronousPivotComputationExecutor.execute(fixture(), {allocationLimit: used - 1});
  await expect(limited.result).rejects.toBeInstanceOf(PivotAllocationLimitError);
  expect(limited.allocatedCells).toBeLessThan(used);
  const empty = synchronousPivotComputationExecutor.execute(fixture(), {allocationLimit: 0});
  await expect(empty.result).rejects.toBeInstanceOf(PivotAllocationLimitError);
  expect(empty.allocatedCells).toBe(0);
});

it("carries per-request limits and accounting through cached worker computations", () => {
  const input = fixture(), cache: PivotComputationTransportDatasetCache = new Map();
  const run = (limit: number, reuse = false) => executePivotComputationTransportRequest(
    createPivotComputationTransportRequest(input, {datasetId: "source", allocationLimit: limit,
      includeDataset: !reuse, reuseDatasetOutput: reuse}), cache);
  const first = run(10_000);
  expect(first.ok).toBe(true); expect(first.allocatedCells).toBeGreaterThan(0);
  const output = restorePivotComputationTransportOutput(first);
  const limited = run(0, true);
  expect(limited).toMatchObject({ok: false, allocatedCells: 0, error: {name: "PivotAllocationLimitError"}});
  expect(() => restorePivotComputationTransportOutput(limited)).toThrow(PivotAllocationLimitError);
  const reused = run(10_000, true);
  expect(reused).toMatchObject({ok: true, datasetOutputOmitted: true});
  expect(reused.allocatedCells).toBeGreaterThan(0);
  expect(restorePivotComputationTransportOutput(reused, output)).toEqual(output);
});

it("bounds encoded error payload decoding before sparse array materialization", () => {
  const request = createPivotComputationTransportRequest(fixture(), {allocationLimit: 1});
  const response = executePivotComputationTransportRequest({...request, spreadsheetErrorsEncoded: true,
    payload: {records: new Array(100_000_000)}});
  expect(response).toMatchObject({ok: false, error: {name: "PivotAllocationLimitError"}});
  expect(response.allocatedCells).toBeLessThanOrEqual(1);
});

it("accounts for error encoding and decoding and preserves numeric totals", () => {
  const input = fixture();
  (input.records[0] as Record<string, unknown>).group = new SpreadsheetError(ErrorType.NA, "missing");
  const request = createPivotComputationTransportRequest(input, {allocationLimit: 10_000});
  const response = executePivotComputationTransportRequest(request);
  expect(response).toMatchObject({ok: true, spreadsheetErrorsEncoded: true});
  expect(restorePivotComputationTransportOutput(response)).toEqual(computePivotOutput(input));
  expect(response.allocatedCells).toBeGreaterThan(0);
  const exact = executePivotComputationTransportRequest({...request, allocationLimit: response.allocatedCells});
  expect(exact.ok).toBe(true);
  const short = executePivotComputationTransportRequest({...request, allocationLimit: response.allocatedCells - 1});
  expect(short).toMatchObject({ok: false, error: {name: "PivotAllocationLimitError"}});
});

it.each([-1, NaN, Infinity, Number.MAX_SAFE_INTEGER + 1])("rejects invalid allocation limit %s", allocationLimit => {
  expect(() => createPivotComputationTransportRequest(fixture(), {allocationLimit})).toThrow(/allocation limit/);
  expect(() => synchronousPivotComputationExecutor.execute(fixture(), {allocationLimit})).toThrow(/allocation limit/);
  const request = createPivotComputationTransportRequest(fixture());
  expect(executePivotComputationTransportRequest({...request, allocationLimit})).toMatchObject({ok: false, allocatedCells: 0});
});
