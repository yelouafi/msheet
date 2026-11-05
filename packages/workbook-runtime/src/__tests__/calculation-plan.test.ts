import {captureEvaluationClock} from "@msheet/core/temporal";
import {logicalStorageData} from "./helpers/logical-storage-data";
import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {planCalculation, prepareCalculation} from "../features/calculation";
import {createFormulaEnvironment} from "../formula-environment";
import {createCommandBudget, DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";
import {storedCells} from "../internal/cell-store";
import type {CellChange} from "../internal/cell-store";
import type {AuthoredCell} from "../model/workbook";

async function fixture() {
  const calls: number[] = [];
  const packs = [{functions: [{id: "watch", canonicalName: "WATCH", category: "test",
    impl: () => {calls.push(calls.length); return {kind: "number" as const, value: 7};}}]}];
  const runtime = new WorkbookRuntime({rows: 600, cols: 5, formulaFunctionPacks: packs}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes:
    Array.from({length: 400}, (_, row) => ({row, col: 0, input: "=WATCH()+1"})),
  })).status).toBe("committed");
  calls.length = 0;
  const state = runtime.read().state;
  const input = () => ({sheets: state.document.sheets, names: state.document.namedRanges,
    previousVolatileFormulas: state.calculation.volatileFormulas, previousSpillAnchors: state.calculation.spillAnchors,
    previousReadIndex: state.calculation.readIndex, previousCells: state.calculation.cells,
    previousPrograms: state.calculation.programs, previousDependencies: state.calculation.dependencies,
    changes: {}, settings: state.document.settings, registry: createFormulaEnvironment(packs),
    clock: captureEvaluationClock(new Date(0)), limits: DEFAULT_CALCULATION_LIMITS, budget: createCommandBudget(DEFAULT_CALCULATION_LIMITS), full: true});
  return {runtime, calls, input};
}

it("pauses and resumes calculation without replaying completed formulas or changing its retained input", async () => {
  const {runtime, calls, input} = await fixture();
  const before = runtime.read(), document = runtime.snapshot().document();
  const plan = planCalculation(input());
  let step = plan.next(), pauses = 0;
  while (!step.done) {
    pauses++;
    expect(step.value).toBeUndefined();
    expect(runtime.read()).toBe(before);
    expect(runtime.snapshot().document()).toEqual(document);
    expect(calls.length).toBeLessThanOrEqual(400);
    await Promise.resolve();
    step = plan.next();
  }
  expect(pauses).toBeGreaterThan(1);
  expect(calls).toHaveLength(400);
  const result = step.value;
  for (const [, , cell] of storedCells(result.cells["sheet-1"])) expect(cell.value).toEqual({kind: "number", value: 8});
  const full = prepareCalculation(input());
  expect([...storedCells(result.cells["sheet-1"])]).toEqual([...storedCells(full.cells["sheet-1"])]);
  expect(logicalStorageData(result.dependencies)).toEqual(logicalStorageData(full.dependencies));
  expect(logicalStorageData(result.programs)).toEqual(logicalStorageData(full.programs));
  expect(logicalStorageData(result.spillAnchors)).toEqual(logicalStorageData(full.spillAnchors));
  runtime.dispose();
});

it("can abandon a paused calculation without evaluating remaining formulas or publishing partial results", async () => {
  const {runtime, calls, input} = await fixture();
  const before = runtime.read();
  const plan = planCalculation(input());
  let step = plan.next();
  expect(step.done).toBe(false);
  expect(calls).toHaveLength(0);
  while (!step.done && calls.length === 0) step = plan.next();
  expect(step.done).toBe(false);
  const evaluated = calls.length;
  expect(evaluated).toBeGreaterThan(0);
  expect(evaluated).toBeLessThan(400);
  plan.return(undefined as never);
  expect(plan.next().done).toBe(true);
  expect(calls).toHaveLength(evaluated);
  expect(runtime.read()).toBe(before);
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "usable"}]})).status).toBe("committed");
  runtime.dispose();
});

it("can cancel initial preparation before invoking any formula implementation", async () => {
  const {runtime, calls, input} = await fixture();
  const before = runtime.read(), document = runtime.snapshot().document();
  const plan = planCalculation(input());
  expect(plan.next().done).toBe(false);
  expect(calls).toHaveLength(0);
  plan.return(undefined as never);
  expect(plan.next().done).toBe(true);
  expect(runtime.read()).toBe(before);
  expect(runtime.snapshot().document()).toEqual(document);
  expect(calls).toHaveLength(0);
  runtime.dispose();
});

it("resumes compilation checkpoints before evaluating newly authored formula programs", async () => {
  const {runtime, calls, input} = await fixture();
  const source = input();
  const changes: CellChange<AuthoredCell>[] = [...storedCells<AuthoredCell>(source.sheets["sheet-1"].cells)].map(([row, col, value]) => ({
    row, col, before: {present: false}, after: {present: true, value},
  }));
  const plan = planCalculation({...source, previousPrograms: {}, changes: {"sheet-1": changes}});
  let step = plan.next();
  expect(step.done).toBe(false);
  expect(calls).toHaveLength(0);
  let pauses = 1;
  while (!step.done) {
    step = plan.next();
    if (!step.done) pauses++;
  }
  expect(pauses).toBeGreaterThan(3);
  expect(calls).toHaveLength(400);
  expect([...storedCells(step.value.programs["sheet-1"])]).toHaveLength(400);
  for (const [, , cell] of storedCells(step.value.cells["sheet-1"])) expect(cell.value).toEqual({kind: "number", value: 8});
  runtime.dispose();
});

it("can abandon dependency finalization after every formula has evaluated", async () => {
  const {runtime, calls, input} = await fixture();
  const before = runtime.read();
  const plan = planCalculation(input());
  let step = plan.next();
  while (!step.done && calls.length < 400) step = plan.next();
  expect(step.done).toBe(false);
  expect(calls).toHaveLength(400);
  expect(runtime.read()).toBe(before);
  plan.return(undefined as never);
  expect(plan.next().done).toBe(true);
  expect(runtime.read()).toBe(before);
  expect(calls).toHaveLength(400);
  runtime.dispose();
});
