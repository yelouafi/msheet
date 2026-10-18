import assert from "node:assert/strict";
import {createHash} from "node:crypto";
import {getHeapStatistics} from "node:v8";
import {WorkbookRuntime} from "../../../src/WorkbookRuntime";
import {readStoredCell} from "../../../src/internal/cell-store";
import {FORMULA_FUNCTION_PACKS} from "../../../../formula-packs-full-preset/src/index";

const [profile, observation = "timing", rowsText = "100000"] = process.argv.slice(2);
assert(["mixed", "numeric"].includes(profile));
assert(["timing", "memory"].includes(observation));
const rows = Number(rowsText);
assert(Number.isInteger(rows) && rows >= 1000 && rows <= 100_000);
const cols = profile === "numeric" ? 10 : 2, sheetId = "sheet-1";
const formulas = rows * (cols - 1), fixedTime = 1720000000000, NativeDate = Date;
globalThis.Date = class extends NativeDate {
  constructor(value?: string | number | Date) {super(value === undefined ? fixedTime : value);}
  static override now() {return fixedTime;}
} as DateConstructor;
Math.random = () => 0.5;
const runtime = new WorkbookRuntime({rows, cols, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
const phases: {name: string; ms: number; editedCells: number; affectedFormulas: number}[] = [];
const histories: unknown[] = [], snapshots: unknown[] = [];
let firstSnapshot: ReturnType<WorkbookRuntime["snapshot"]> | undefined;
const memory = () => ({...process.memoryUsage(), peakRss: process.resourceUsage().maxRSS * 1024});
async function collect() {
  assert.equal(typeof (globalThis as {gc?: () => void}).gc, "function");
  for (let pass = 0; pass < 2; pass++) {
    await new Promise<void>(resolve => setImmediate(resolve));
    (globalThis as {gc: () => void}).gc();
  }
}
function base(row: number) {return profile === "numeric" ? (row * 37) % 1009 - 504 : 1;}
function input(row: number, value: number) {return String(value);}
function formula(row: number, col: number) {
  if (profile === "mixed") return row % 4 === 0 ? `=A${row + 1}+1`
    : row % 4 === 1 ? '="text"' : row % 4 === 2 ? "=TRUE()" : "=1/0";
  return col === 1 ? `=A${row + 1}*2+1` : `=${String.fromCharCode(64 + col)}${row + 1}+1`;
}
async function execute(name: string, writes: {row: number; col: number; input: string}[], affectedFormulas: number,
  keepHistory = false) {
  const started = performance.now();
  const result = await runtime.execute({kind: "cells.write", sheetId, writes});
  const ms = performance.now() - started;
  assert.equal(result.status, "committed", name);
  if (result.status !== "committed") throw Error(name);
  phases.push({name, ms, editedCells: writes.length, affectedFormulas});
  if (keepHistory) {
    histories.push(result.commit.history);
    if (observation === "memory") snapshots.push(runtime.snapshot());
  }
  return result.commit.history;
}
function fingerprint() {
  const state = runtime.read().state, hash = createHash("sha256");
  for (let row = 0; row < rows; row++) for (let col = 1; col < cols; col++) {
    const cell = readStoredCell(state.calculation.cells[sheetId], row, col);
    const trace = readStoredCell(state.calculation.dependencies[sheetId], row, col);
    assert(cell.present && trace.present, `Missing ${row}:${col}`);
    hash.update(JSON.stringify([row, col, cell.value, trace.value]));
  }
  return hash.digest("hex");
}
function verify(rowsToCheck: readonly number[], delta: number) {
  const cells = runtime.read().state.calculation.cells[sheetId];
  for (const row of rowsToCheck) {
    const cell = readStoredCell(cells, row, 1);
    assert(cell.present);
    if (profile === "numeric" || row % 4 === 0) {
      const value = cell.value.value;
      assert(value && typeof value === "object" && value.kind === "number");
      assert.equal(value.value, profile === "numeric" ? (base(row) + delta) * 2 + 1 : base(row) + delta + 1);
    }
  }
}

try {
  const constructionStarted = performance.now();
  for (let first = 0; first < rows; first += 20_000) {
    const writes = Array.from({length: Math.min(20_000, rows - first)}, (_, index) =>
      ({row: first + index, col: 0, input: input(first + index, base(first + index))}));
    await execute(`literal-${first}`, writes, 0);
  }
  const formulaBatch: {row: number; col: number; input: string}[] = [];
  for (let row = 0; row < rows; row++) for (let col = 1; col < cols; col++) {
    formulaBatch.push({row, col, input: formula(row, col)});
    if (formulaBatch.length === 20_000) {
      const batch = formulaBatch.splice(0);
      await execute(`formula-${row}-${col}`, batch, batch.length);
    }
  }
  if (formulaBatch.length) {
    const batch = formulaBatch.splice(0);
    await execute("formula-last", batch, batch.length);
  }
  const constructionMs = performance.now() - constructionStarted;
  firstSnapshot = runtime.snapshot();
  const initialFingerprint = fingerprint();
  const retainedInitial = observation === "memory" ? (await collect(), memory()) : undefined;
  const commands: [string, number[], number][] = [
    ["single-edit", [0], 1_000],
    ["clustered-edit", Array.from({length: 32}, (_, row) => row), 2_000],
    ["dispersed-edit", Array.from({length: 32}, (_, index) => index * Math.floor(rows / 32)), 3_000],
    ["bulk-value-change", Array.from({length: Math.min(20_000, rows)}, (_, row) => row), 4_000],
  ];
  for (const [name, selected, delta] of commands) {
    const history = await execute(name, selected.map(row => ({row, col: 0, input: input(row, base(row) + delta)})),
      selected.length * (cols - 1), true);
    verify(selected, delta);
    if (name === "dispersed-edit") {
      const after = runtime.read().state;
      assert.equal((await runtime.restore(history as Parameters<WorkbookRuntime["restore"]>[0], "undo")).status, "committed");
      assert.equal((await runtime.restore(history as Parameters<WorkbookRuntime["restore"]>[0], "redo")).status, "committed");
      assert.equal(runtime.read().state, after);
      verify(selected, delta);
    }
  }
  const recalcStarted = performance.now();
  assert.equal((await runtime.execute({kind: "workbook.recalculate", mode: "all"})).status, "committed");
  phases.push({name: "full-recalculation", ms: performance.now() - recalcStarted, editedCells: 0, affectedFormulas: formulas});
  const finalFingerprint = fingerprint();
  const retained = firstSnapshot.cell(sheetId, {row: 0, col: 1})?.value;
  assert(retained && typeof retained === "object" && retained.kind === "number");
  assert.equal(retained.value, profile === "numeric" ? base(0) * 2 + 1 : 2);
  if (observation === "memory") {
    for (let step = 0; step < 50; step++) {
      const selected = Array.from({length: 32}, (_, index) => index * Math.floor(rows / 32));
      await execute(`churn-${step}`, selected.map(row => ({row, col: 0, input: input(row, base(row) + 10_000 + step)})),
        selected.length * (cols - 1), true);
    }
  }
  const withHistory = observation === "memory" ? (await collect(), memory()) : undefined;
  histories.length = 0; snapshots.length = 0; firstSnapshot = undefined;
  const withoutHistory = observation === "memory" ? (await collect(), memory()) : undefined;
  console.log(JSON.stringify({profile, observation, rows, cols, formulas, node: process.version,
    heapLimit: getHeapStatistics().heap_size_limit, constructionMs, phases, initialFingerprint,
    finalFingerprint, retainedInitial, withHistory, withoutHistory, operatingPeakRss: memory().peakRss}));
} finally {runtime.dispose();}
