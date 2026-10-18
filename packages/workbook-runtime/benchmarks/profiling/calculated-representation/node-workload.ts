import assert from "node:assert/strict";
import {createHash} from "node:crypto";
import {getHeapStatistics} from "node:v8";
import {WorkbookRuntime} from "../../../src/WorkbookRuntime";
import {loadWorkbookRuntime} from "../../../src/index";
import {readStoredCell} from "../../../src/internal/cell-store";
import {cellCodec} from "../../../src/internal/cell-store-root";
import {FORMULA_FUNCTION_PACKS} from "../../../../formula-packs-full-preset/src/index";
import {assertComparatorParity, benchmarkDiagnostic, benchmarkRepresentation} from "./codec";
import {assertRepresentation, calculatedCensus} from "./census";
import {installProbe} from "./probe";

const [rowsText = "100000", observation = "timing"] = process.argv.slice(2);
const rows = Number(rowsText), sheetId = "sheet-1";
assert(Number.isInteger(rows) && rows >= 1000 && rows <= 250000);
assert(["timing", "memory"].includes(observation));
const fixedTime = 1720000000000, NativeDate = Date;
globalThis.Date = class extends NativeDate {
  constructor(value?: string | number | Date) {super(value === undefined ? fixedTime : value);}
  static override now() {return fixedTime;}
} as DateConstructor;
Math.random = () => 0.5;
assertComparatorParity();
const probe = benchmarkDiagnostic ? installProbe() : undefined;
const onError = (error: unknown) => {throw error;};
const runtime = new WorkbookRuntime({rows: rows + 2, cols: 3,
  formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, onError);
const phases: Record<string, unknown>[] = [];
const histories: unknown[] = [], snapshots: unknown[] = [];
let firstSnapshot: ReturnType<WorkbookRuntime["snapshot"]> | undefined;
const peakRss = () => process.resourceUsage().maxRSS * 1024;
const memory = () => ({...process.memoryUsage(), peakRss: peakRss()});
async function collect() {
  assert.equal(observation, "memory");
  assert.equal(typeof (globalThis as any).gc, "function", "Memory mode requires --expose-gc.");
  for (let index = 0; index < 2; index++) {
    await new Promise<void>(resolve => setImmediate(resolve));
    (globalThis as any).gc();
  }
}
function census() {
  const cells = runtime.read().state.calculation.cells[sheetId];
  if (!!(cellCodec(cells) as any)?.benchmarkReference !== (benchmarkRepresentation === "reference"))
    throw Error("Calculated store root uses the wrong codec.");
  const result = calculatedCensus(cells);
  assertRepresentation(result, benchmarkRepresentation);
  return result;
}
async function phase(name: string, command: Parameters<WorkbookRuntime["execute"]>[0], keepHistory = false) {
  const before = memory(), beforeCounters = probe?.snapshot(), started = performance.now();
  const result = await runtime.execute(command);
  const ms = performance.now() - started, after = memory();
  assert.equal(result.status, "committed", `${name} rejected`);
  if (result.status !== "committed") throw Error(name);
  if (keepHistory) {histories.push(result.commit.history); snapshots.push(runtime.snapshot());}
  phases.push({name, ms, before, after, census: census(), counters: beforeCounters && probe?.since(beforeCounters)});
  return result.commit.history;
}
function fingerprint() {
  const state = runtime.read().state, hash = createHash("sha256");
  for (let row = 0; row < rows; row++) {
    const cell = readStoredCell(state.calculation.cells[sheetId], row, 1);
    const trace = readStoredCell(state.calculation.dependencies[sheetId], row, 1);
    assert(cell.present && trace.present, `Missing calculated row ${row}`);
    hash.update(JSON.stringify([row, cell.value, trace.value]));
    const value = cell.value.value;
    if (row % 4 === 0) assert.equal(value.kind, "number");
    else if (row % 4 === 1) assert.equal(value, "text");
    else if (row % 4 === 2) assert.equal(value, true);
    else {assert.equal(value.kind, "error"); assert.equal(value.type, "#DIV/0!");}
  }
  return hash.digest("hex");
}
function validateReload() {
  const documentStarted = performance.now(), document = runtime.snapshot().document();
  const documentMs = performance.now() - documentStarted;
  const documentDigest = createHash("sha256").update(JSON.stringify(document)).digest("hex");
  const reloadStarted = performance.now();
  const loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, onError);
  const reloadMs = performance.now() - reloadStarted;
  assert.equal(loaded.status, "loaded");
  if (loaded.status !== "loaded") throw Error("Reload rejected.");
  assert.deepEqual(loaded.runtime.snapshot().document(), document);
  loaded.runtime.dispose();
  return {documentDigest, documentMs, reloadMs};
}

try {
  const batch = 20_000;
  for (let first = 0; first < rows; first += batch) {
    const last = Math.min(rows, first + batch);
    await phase(`literal-${first}`, {kind: "cells.write", sheetId,
      writes: Array.from({length: last - first}, (_, index) => ({row: first + index, col: 0, input: "1"}))});
  }
  for (let first = 0; first < rows; first += batch) {
    const last = Math.min(rows, first + batch);
    await phase(`formula-${first}`, {kind: "cells.write", sheetId,
      writes: Array.from({length: last - first}, (_, index) => {
        const row = first + index;
        return {row, col: 1, input: row % 4 === 0 ? `=A${row + 1}+1`
          : row % 4 === 1 ? '="text"' : row % 4 === 2 ? "=TRUE()" : "=1/0"};
      })});
  }
  firstSnapshot = runtime.snapshot();
  const initialFingerprint = fingerprint();
  if (observation === "memory") {await collect(); phases.push({name: "retained-initial", memory: memory()});}
  await phase("single-edit", {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "2"}]}, true);
  await phase("clustered-edit", {kind: "cells.write", sheetId,
    writes: Array.from({length: 32}, (_, index) => ({row: index, col: 0, input: "3"}))}, true);
  let dispersed: unknown = await phase("dispersed-edit", {kind: "cells.write", sheetId,
    writes: Array.from({length: 32}, (_, index) => ({row: index * Math.floor(rows / 32), col: 0, input: "4"}))}, true);
  let afterDispersed: unknown = runtime.read().state;
  assert.equal((await runtime.restore(dispersed as Parameters<WorkbookRuntime["restore"]>[0], "undo")).status, "committed");
  assert.equal((await runtime.restore(dispersed as Parameters<WorkbookRuntime["restore"]>[0], "redo")).status, "committed");
  assert.equal(runtime.read().state, afterDispersed, "Redo must restore exact version.");
  dispersed = undefined; afterDispersed = undefined;
  await phase("full-recalculation", {kind: "workbook.recalculate", mode: "all"}, true);
  const finalFingerprint = fingerprint();
  assert.deepEqual({...firstSnapshot.cell(sheetId, {row: 0, col: 1})?.value}, {kind: "number", value: 2});
  const {documentDigest, documentMs, reloadMs} = validateReload();
  if (observation === "memory") {
    let churnMs = 0;
    for (let step = 0; step < 50; step++) {
      const started = performance.now();
      const result = await runtime.execute({kind: "cells.write", sheetId,
        writes: Array.from({length: 32}, (_, index) =>
          ({row: index * Math.floor(rows / 32), col: 0, input: String(step + 5)}))});
      churnMs += performance.now() - started;
      assert.equal(result.status, "committed");
      if (result.status !== "committed") throw Error("History churn rejected.");
      histories.push(result.commit.history); snapshots.push(runtime.snapshot());
    }
    phases.push({name: "history-churn-50", ms: churnMs, census: census(), counters: probe?.snapshot()});
    assert.deepEqual({...firstSnapshot.cell(sheetId, {row: 0, col: 1})?.value}, {kind: "number", value: 2});
  }
  const withHistory = observation === "memory" ? (await collect(), memory()) : undefined;
  histories.length = 0; snapshots.length = 0; firstSnapshot = undefined;
  const withoutHistory = observation === "memory" ? (await collect(), memory()) : undefined;
  const resource = new WorkbookRuntime({rows: 66, cols: 2,
    formulaFunctionPacks: FORMULA_FUNCTION_PACKS,
    calculationLimits: {maxCellReads: 32, maxMaterializedCells: 32}}, onError);
  try {
    const setup = await resource.execute({kind: "cells.write", sheetId,
      writes: Array.from({length: 64}, (_, row) => ({row, col: 0, input: "1"}))});
    assert.equal(setup.status, "committed");
    const limited = await resource.execute({kind: "cells.write", sheetId,
      writes: [{row: 0, col: 1, input: "=SUM(A1:A64)"}]});
    assert.equal(limited.status, "committed");
    const result = readStoredCell(resource.read().state.calculation.cells[sheetId], 0, 1);
    assert(result.present && result.value.value.kind === "error");
    phases.push({name: "resource-limit", value: result.value.value});
  } finally {resource.dispose();}
  console.log(JSON.stringify({representation: benchmarkRepresentation, diagnostic: benchmarkDiagnostic,
    observation, rows, formulas: rows, node: process.version, heapLimit: getHeapStatistics().heap_size_limit,
    phases, initialFingerprint, finalFingerprint, documentDigest, documentMs, reloadMs,
    withHistory, withoutHistory, finalMemory: memory()}));
} finally {
  runtime.dispose();
}
