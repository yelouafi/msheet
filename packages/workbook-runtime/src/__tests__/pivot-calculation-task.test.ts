import {createPivotCalculationCache} from "../features/pivot-calculation-cache";
import {PivotExecutorError} from "../features/pivot-executor-error";
import { expect, it, vi } from "vitest";
import { computePivotOutput, normalizePivotDefinition, synchronousPivotComputationExecutor,
  type PivotComputationOutput, type PivotDefinition, type ResolvedPivotSource } from "@msheet/pivot";
import { numberBackend } from "@msheet/core/numeric";
import { storeDomainData, restoreDomainData } from "../model/domain-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { preparePivotCalculation } from "../features/pivot-calculation";
import { completePivotCalculation } from "../features/pivot-calculation-completion";
import { startPivotCalculation } from "../features/pivot-calculation-task";
import {ownData} from "../internal/owned-data";
import {ErrorType, SpreadsheetError} from "@msheet/core/errors";
import type {ComputePivotResultInput, PivotComputationExecutor} from "@msheet/pivot";

function fixture(grouping: Partial<PivotDefinition> = {}) {
  const source: ResolvedPivotSource = {source: {id: "s", kind: "range", revision: 1, sheetId: "data",
    range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["x"]}, sheetId: "data",
    fields: [{id: "x", name: "Amount", kind: grouping.dateGroupings?.length ? "date" : "number", sourceColumn: 0}],
    records: [{x: numberBackend.fromNumber(1)}, {x: numberBackend.fromNumber(2)}], sourceRows: [1, 2], headerRow: 0,
    dataRange: {start: {row: 1, col: 0}, end: {row: 2, col: 0}}};
  return {source: storeDomainData(source), definition: storeDomainData(normalizePivotDefinition({rowFieldIds: ["x"], columnFieldIds: [], filters: [],
    measures: [{id: "count", sourceFieldId: "x", caption: "Count", summarizeBy: "count"}], ...grouping})),
    locale: "fr-FR", budget: createCalculationBudget(resolveCalculationLimits())};
}
function output(input = fixture()) {
  const source = restoreDomainData(input.source);
  return computePivotOutput({fields: source.fields, records: source.records, definition: restoreDomainData(input.definition), locale: input.locale});
}

it("matches synchronous calculation and retains only captured snapshots", async () => {
  const input = fixture();
  const expected = preparePivotCalculation(input);
  const actual = await startPivotCalculation(input, synchronousPivotComputationExecutor).result;
  expect(actual).toEqual(expected);
  expect(actual.sourceSnapshot).toBe(input.source);
  expect(actual.definitionSnapshot).toBe(input.definition);
  expect(Object.isFrozen(actual.layout.cells)).toBe(true);
});

it.each<Partial<PivotDefinition>>([
  {dateGroupings: [{fieldId: "x", levels: ["year", "month"]}]},
  {numericGroupings: [{fieldId: "x", start: numberBackend.fromNumber(0), end: numberBackend.fromNumber(10), step: numberBackend.fromNumber(5)}]},
  {manualGroupings: [{fieldId: "x", fieldName: "Groups", groups: [{id: "g", name: "Both", items: [numberBackend.fromNumber(1), numberBackend.fromNumber(2)]}]}]},
])("accepts domain-produced grouped definitions: %j", async grouping => {
  const input = fixture(grouping);
  expect(await startPivotCalculation(input, synchronousPivotComputationExecutor).result).toEqual(preparePivotCalculation(input));
});

it("rejects changed schemas, authoring definitions, source counts and injected snapshots", () => {
  const input = fixture();
  const variants = [
    {...output(input), fields: [{...output(input).fields[0], name: "Other"}]},
    {...output(input), definition: {...output(input).definition, reportLayout: "compact"}},
    {...output(input), result: {...output(input).result, sourceRecordCount: 3}},
    {...output(input), sourceSnapshot: input.source},
  ];
  // Use an explicit presentation change irrespective of normalization defaults.
  variants[1].definition.reportLayout = input.definition.reportLayout === "compact" ? "tabular" : "compact";
  for (const value of variants) expect(() => completePivotCalculation(input, value)).toThrow(TypeError);
});

it("detaches host inputs and returned values", async () => {
  const input = fixture(), returned = output(input);
  const task = startPivotCalculation(input, {execute(value) {
    (value.fields[0] as {name: string}).name = "Host changed input";
    return {result: Promise.resolve(returned), allocatedCells: 0, cancel() {}};
  }});
  const accepted = await task.result;
  returned.fields[0].name = "Host changed output";
  expect(input.source.fields[0].name).toBe("Amount");
  expect(accepted.fields[0].name).toBe("Amount");
});

it("reuses only unchanged owned datasets for an immutable-input executor", async () => {
  const input = fixture(), received: ComputePivotResultInput[] = [];
  const executor: PivotComputationExecutor = {acceptsImmutableDataset: true, execute(value, options) {
    received.push(value);
    expect(Object.isFrozen(value.fields)).toBe(true); expect(Object.isFrozen(value.records)).toBe(true);
    expect(Reflect.set(value.fields[0], "name", "Host changed input")).toBe(false);
    expect(Reflect.set(value.records[0], "x", 999)).toBe(false);
    const cell = value.records[0].x;
    if (cell && typeof cell === "object") expect(Reflect.set(cell, "value", 999)).toBe(false);
    return synchronousPivotComputationExecutor.execute(value, options);
  }};
  const run = async (source = input.source, definition = input.definition) => {
    const captured = {...input, source, definition, budget: createCalculationBudget(resolveCalculationLimits())};
    expect(await startPivotCalculation(captured, executor).result).toEqual(preparePivotCalculation({...captured,
      budget: createCalculationBudget(resolveCalculationLimits())}));
  };
  await run();
  await run(input.source, ownData({...input.definition, rowFieldIds: []}));
  expect(received[1].fields).toBe(received[0].fields); expect(received[1].records).toBe(received[0].records);
  expect(received[1].definition).not.toBe(received[0].definition);
  await run(ownData({...input.source, fields: ownData([{...input.source.fields[0], name: "Changed"}])}));
  expect(received[2].fields).not.toBe(received[0].fields); expect(received[2].records).not.toBe(received[0].records);
  const errors = ownData({...input.source, records: storeDomainData([{x: new SpreadsheetError(ErrorType.NA, "Missing")}, {x: numberBackend.fromNumber(4)}])});
  await run(errors); await run(errors);
  expect(received[3].records).not.toBe(received[0].records);
  expect(received[4].records).toBe(received[3].records);
  expect(received[3].records[0].x).toBeInstanceOf(SpreadsheetError);
  expect(Object.isFrozen(received[3].records[0].x)).toBe(true);
  expect(Reflect.set(received[3].records[0].x as object, "type", ErrorType.REF)).toBe(false);
});

it("charges each immutable dataset reuse against that command's remaining allocation budget", async () => {
  const input = fixture(), inputs: ComputePivotResultInput[] = [];
  const executor: PivotComputationExecutor = {acceptsImmutableDataset: true, execute(value, options) {
    inputs.push(value); return synchronousPivotComputationExecutor.execute(value, options);
  }};
  await startPivotCalculation(input, executor).result;
  const budget = createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1}));
  await expect(startPivotCalculation({...input, budget}, executor).result).rejects.toThrow("maxMaterializedCells");
  expect(inputs[1].records).toBe(inputs[0].records);
  expect(inputs[1].fields).toBe(inputs[0].fields);
});

it.each([undefined, -1, 1.5, Infinity, Number.MAX_SAFE_INTEGER])("rejects invalid executor accounting %s before traversing output", async allocatedCells => {
  const getter = vi.fn();
  const returned = Object.defineProperty({}, "fields", {get: getter}) as PivotComputationOutput;
  const task = startPivotCalculation(fixture(), {execute: () => ({result: Promise.resolve(returned), allocatedCells, cancel() {}})});
  await expect(task.result).rejects.toThrow("allocation accounting");
  expect(getter).not.toHaveBeenCalled();
});

it("cancels immediately, once, even when the host throws and later returns invalid data", async () => {
  let finish!: (value: PivotComputationOutput) => void;
  const pending = new Promise<PivotComputationOutput>(resolve => {finish = resolve;});
  const cancel = vi.fn(() => {throw new Error("Host cancellation failed");});
  const task = startPivotCalculation(fixture(), {execute: () => ({result: pending, allocatedCells: 0, cancel})});
  const rejected = expect(task.result).rejects.toThrow("cancelled");
  task.cancel(); task.cancel();
  await rejected;
  const getter = vi.fn();
  finish(Object.defineProperty({}, "fields", {get: getter}) as PivotComputationOutput);
  await Promise.resolve();
  expect(cancel).toHaveBeenCalledTimes(1);
  expect(getter).not.toHaveBeenCalled();
});

it("propagates host rejection and ignores cancellation after settlement", async () => {
  const cancel = vi.fn(), failure = new Error("Worker failed");
  const task = startPivotCalculation(fixture(), {execute: () => ({result: Promise.reject(failure), cancel})});
  await expect(task.result).rejects.toBeInstanceOf(PivotExecutorError);
  await expect(task.result).rejects.toThrow(failure.message);
  task.cancel(); expect(cancel).not.toHaveBeenCalled();
});

it("uses the command's remaining budget at completion, including work done while waiting", async () => {
  const input = fixture();
  let finish!: (value: PivotComputationOutput) => void;
  const pending = new Promise<PivotComputationOutput>(resolve => {finish = resolve;});
  const task = startPivotCalculation(input, {execute: (_value, options) => {
    expect(options?.allocationLimit).toBe(input.budget.remaining("maxMaterializedCells"));
    return {result: pending, allocatedCells: 2, cancel() {}};
  }});
  input.budget.charge("maxMaterializedCells", input.budget.remaining("maxMaterializedCells") - 1);
  finish(output(input));
  await expect(task.result).rejects.toThrow("maxMaterializedCells");
});

it("rejects malformed and oversized output without invoking accessors", async () => {
  for (const huge of [false, true]) {
    const getter = vi.fn();
    const returned = huge ? {fields: new Array(0xffffffff)} : Object.defineProperty({}, "fields", {get: getter});
    const task = startPivotCalculation(fixture(), {execute: () => ({result: Promise.resolve(returned as PivotComputationOutput), allocatedCells: 0, cancel() {}})});
    await expect(task.result).rejects.toThrow(huge ? "maxMaterializedCells" : "accessors");
    expect(getter).not.toHaveBeenCalled();
  }
});

it("rejects grouping rules that differ from the capture", () => {
  const input = fixture({numericGroupings: [{fieldId: "x", start: numberBackend.fromNumber(0), end: numberBackend.fromNumber(10), step: numberBackend.fromNumber(5)}]});
  const returned = output(input);
  returned.definition.numericGroupings[0].step = numberBackend.fromNumber(1);
  expect(() => completePivotCalculation(input, returned)).toThrow("captured grouping rules");
});


it("reuses validated computations only for equal data, schema, definition and locale", async () => {
  const cache = createPivotCalculationCache(), calls = vi.fn(synchronousPivotComputationExecutor.execute);
  const executor: PivotComputationExecutor = {execute: calls};
  const original = fixture();
  const result = await startPivotCalculation(original, executor, cache).result;
  const equal = fixture();
  const reused = await startPivotCalculation(equal, executor, cache).result;
  expect(calls).toHaveBeenCalledTimes(1);
  expect(reused.result).toBe(result.result);
  expect(reused.sourceSnapshot).toBe(equal.source);
  expect(reused.definitionSnapshot).toBe(equal.definition);
  const variants = [
    {...fixture(), locale: "en-US"},
    {...fixture(), source: ownData({...original.source, records: [{x: {kind: "number" as const, value: 9}}, original.source.records[1]]})},
    {...fixture(), source: ownData({...original.source, fields: [{...original.source.fields[0], name: "Renamed"}]})},
    {...fixture(), definition: ownData({...original.definition, measures: [{...original.definition.measures[0], caption: "Renamed"}]})},
  ];
  for (const input of variants) await startPivotCalculation(input, executor, cache).result;
  expect(calls).toHaveBeenCalledTimes(5);
});

it("accounts for cached computation work and bounds input comparison", async () => {
  const cache = createPivotCalculationCache(), input = fixture();
  await startPivotCalculation(input, synchronousPivotComputationExecutor, cache).result;
  const executor = {execute: vi.fn(synchronousPivotComputationExecutor.execute)};
  expect(() => startPivotCalculation({...fixture(), budget: createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1}))}, executor, cache))
    .toThrow("maxMaterializedCells");
  expect(() => startPivotCalculation({...fixture(), budget: createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 1}))}, executor, cache))
    .toThrow("maxExpressionSteps");
  expect(executor.execute).not.toHaveBeenCalled();
});

it.each(["percentOfGrandTotal", "percentOfRowTotal", "percentOfColumnTotal", "percentOfParentRowTotal", "percentOfParentColumnTotal", "percentDifferenceFrom", "percentRunningTotal"] as const)(
  "accepts computed default and explicit formats for %s without changing authored definitions", async kind => {
    for (const displayFormat of [undefined, "", "0.0%"] as const) {
      const valueCalculation = kind === "percentDifferenceFrom" ? {kind, baseFieldId: "x", baseItem: {kind: "previous" as const}}
        : kind === "percentRunningTotal" ? {kind, baseFieldId: "x"} : {kind};
      const input = fixture({measures: [{id: "count", sourceFieldId: "x", caption: "Count", summarizeBy: "count", valueCalculation,
        ...(displayFormat === undefined ? {} : {displayFormat})}]});
      const expected = preparePivotCalculation(input), actual = await startPivotCalculation(input, synchronousPivotComputationExecutor).result;
      expect(actual).toEqual(expected);
      expect(actual.definition.measures).toEqual(input.definition.measures);
      expect(actual.result.measures[0].displayFormat).toBe(displayFormat || "0.00%");
      const returned = output(input);
      for (const changed of [{...returned.result.measures[0], displayFormat: "0.000%"}, {...returned.result.measures[0], caption: "Changed"},
        {...returned.result.measures[0], valueCalculation: {kind: "normal" as const}}]) {
        expect(() => completePivotCalculation(input, {...returned, result: {...returned.result, measures: [changed]}})).toThrow("measures disagree");
      }
    }
  });
