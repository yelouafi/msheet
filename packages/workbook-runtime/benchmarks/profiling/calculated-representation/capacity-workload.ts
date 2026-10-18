import assert from "node:assert/strict";
import {createHash} from "node:crypto";
import {mkdir, readFile, writeFile} from "node:fs/promises";
import {resolve} from "node:path";
import {gunzipSync} from "node:zlib";
import {getHeapStatistics} from "node:v8";
import {WorkbookRuntime} from "../../../src/WorkbookRuntime";
import {readStoredCell} from "../../../src/internal/cell-store";
import {cellCodec} from "../../../src/internal/cell-store-root";
import {FORMULA_FUNCTION_PACKS} from "../../../../formula-packs-full-preset/src/index";
import {RuntimeMsheetFormatAdapter} from "../../../../msheet-format/src/runtime-msheet-adapter";
import {assertComparatorParity, benchmarkRepresentation} from "./codec";
import {assertRepresentation, calculatedCensus} from "./census";

type Profile = "all-formula" | "numeric-heavy";
type Stage = "operating" | "io-export" | "io-reload";
const [profileArg, stageArg, rowsArg = "100000", observation = "timing"] = process.argv.slice(2);
assert(["all-formula", "numeric-heavy"].includes(profileArg));
assert(["operating", "io-export", "io-reload"].includes(stageArg));
assert(["timing", "memory"].includes(observation));
const profile = profileArg as Profile, stage = stageArg as Stage, rows = Number(rowsArg);
assert(Number.isInteger(rows) && rows >= 1000 && rows <= 100000);
const sheetId = "sheet-1", cols = 10, formulaStart = profile === "all-formula" ? 0 : 1;
const formulas = rows * (cols - formulaStart), cells = rows * cols;
const fixedTime = 1720000000000, NativeDate = Date;
globalThis.Date = class extends NativeDate {
  constructor(value?: string | number | Date) {super(value === undefined ? fixedTime : value);}
  static override now() {return fixedTime;}
} as DateConstructor;
Math.random = () => 0.5;
assertComparatorParity();
const onError = (error: unknown) => {throw error;};
const output = resolve(process.cwd(), ".tmp/calculated-representation");
const artifact = resolve(output, `capacity-${benchmarkRepresentation}-${profile}-${rows}.msheet`);
const metadata = artifact + ".json";
const peakRss = () => process.resourceUsage().maxRSS * 1024;
const memory = () => ({...process.memoryUsage(), peakRss: peakRss()});
function digest(value: unknown) {
  const hash = createHash("sha256");
  const visit = (item: any): void => {
    if (Array.isArray(item)) {
      hash.update("[");
      for (const child of item) {visit(child); hash.update(",");}
      hash.update("]");
    } else if (item && typeof item === "object") {
      hash.update("{");
      for (const key of Object.keys(item).sort()) {
        if (item[key] === undefined) continue;
        hash.update(JSON.stringify(key)); hash.update(":"); visit(item[key]); hash.update(",");
      }
      hash.update("}");
    } else hash.update(JSON.stringify(item));
  };
  visit(value);
  return hash.digest("hex");
}
const base = (row: number) => profile === "all-formula" ? row + 1 : (row * 37) % 1009 - 504;
const formulaValue = (value: number, col: number) => profile === "all-formula" ? value + col : value * 2 + col;
const valueInput = (row: number, value: number) => profile === "all-formula" ? `=${value}` : String(value);
const adapter = new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS, resultAgreement: "strict"});

async function collect() {
  assert.equal(observation, "memory");
  assert.equal(typeof (globalThis as any).gc, "function", "Memory mode requires --expose-gc.");
  for (let index = 0; index < 2; index++) {
    await new Promise<void>(resolve => setImmediate(resolve));
    (globalThis as any).gc();
  }
}

function makeRuntime() {
  return new WorkbookRuntime({rows, cols, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, onError);
}

function* inputs() {
  for (let row = 0; row < rows; row++) {
    yield {row, col: 0, input: valueInput(row, base(row))};
    for (let col = 1; col < cols; col++) yield {row, col, input: profile === "numeric-heavy" && col === 1
      ? `=A${row + 1}*2+1` : `=${String.fromCharCode(64 + col)}${row + 1}+1`};
  }
}

function census(runtime: WorkbookRuntime) {
  const calculated = runtime.read().state.calculation.cells[sheetId];
  assert.equal(!!(cellCodec(calculated) as any)?.benchmarkReference, benchmarkRepresentation === "reference");
  const result = calculatedCensus(calculated);
  assertRepresentation(result, benchmarkRepresentation);
  assert.equal(result.packedSlots + result.referenceSlots + result.otherSlots, cells);
  return result;
}

async function build(runtime: WorkbookRuntime) {
  const batches: {cells: number; ms: number}[] = [], batchSize = 20_000;
  let writes: {row: number; col: number; input: string}[] = [];
  const flush = async () => {
    const size = writes.length, started = performance.now();
    const result = await runtime.execute({kind: "cells.write", sheetId, writes});
    assert.equal(result.status, "committed");
    batches.push({cells: size, ms: performance.now() - started});
    writes = [];
    if (batches.length % 10 === 0) console.error(`${profile} ${benchmarkRepresentation}: ${batches.length * batchSize}/${cells} constructed`);
  };
  for (const write of inputs()) {writes.push(write); if (writes.length === batchSize) await flush();}
  if (writes.length) await flush();
  assert.equal(batches.reduce((sum, item) => sum + item.cells, 0), cells);
  return {batches, totalMs: batches.reduce((sum, item) => sum + item.ms, 0), census: census(runtime), memory: memory()};
}

function verifyRows(runtime: WorkbookRuntime, selected: readonly number[], expected: Map<number, number>) {
  const calculated = runtime.read().state.calculation.cells[sheetId];
  let checked = 0;
  for (const row of selected) for (let col = formulaStart; col < cols; col++) {
    const result = readStoredCell(calculated, row, col);
    assert(result.present, `Missing ${row}:${col}`);
    const value = result.value.value;
    assert(value && typeof value === "object");
    assert.deepEqual({...value}, {kind: "number", value: formulaValue(expected.get(row) ?? base(row), col)});
    checked++;
  }
  return checked;
}

function fingerprint(runtime: WorkbookRuntime) {
  const state = runtime.read().state, hash = createHash("sha256");
  const calculated = state.calculation.cells[sheetId], dependencies = state.calculation.dependencies[sheetId];
  for (let row = 0; row < rows; row++) for (let col = formulaStart; col < cols; col++) {
    const cell = readStoredCell(calculated, row, col), trace = readStoredCell(dependencies, row, col);
    assert(cell.present && trace.present, `Missing value/dependency ${row}:${col}`);
    hash.update(JSON.stringify([row, col, cell.value, trace.value]));
  }
  return hash.digest("hex");
}

async function operating() {
  const runtime = makeRuntime(), histories: unknown[] = [], snapshots: unknown[] = [];
  const expected = new Map<number, number>(), phases: Record<string, unknown>[] = [];
  let firstSnapshot: ReturnType<WorkbookRuntime["snapshot"]> | undefined;
  try {
    const construction = await build(runtime);
    firstSnapshot = runtime.snapshot();
    const initialFingerprint = fingerprint(runtime);
    if (observation === "memory") {await collect(); phases.push({name: "retained-initial", memory: memory()});}
    const commands: [string, number[], number][] = [
      ["single-edit", [0], 1_000],
      ["clustered-edit", Array.from({length: 32}, (_, row) => row), 2_000],
      ["dispersed-edit", Array.from({length: 32}, (_, index) => index * Math.floor(rows / 32)), 3_000],
      ["bulk-value-change", Array.from({length: Math.min(rows, 20_000)}, (_, row) => row), 4_000],
    ];
    for (const [name, selected, delta] of commands) {
      const before = memory(), started = performance.now();
      const result = await runtime.execute({kind: "cells.write", sheetId,
        writes: selected.map(row => ({row, col: 0, input: valueInput(row, base(row) + delta)}))});
      const ms = performance.now() - started;
      assert.equal(result.status, "committed");
      if (result.status !== "committed") throw Error(name);
      histories.push(result.commit.history); snapshots.push(runtime.snapshot());
      for (const row of selected) expected.set(row, base(row) + delta);
      const verifiedChangedFormulas = verifyRows(runtime, selected, expected);
      assert.equal(verifiedChangedFormulas, selected.length * (cols - formulaStart));
      phases.push({name, editedCells: selected.length, affectedFormulas: verifiedChangedFormulas,
        ms, before, after: memory(), census: census(runtime)});
      if (name === "dispersed-edit") {
        const after = runtime.read().state;
        assert.equal((await runtime.restore(result.commit.history, "undo")).status, "committed");
        assert.equal((await runtime.restore(result.commit.history, "redo")).status, "committed");
        assert.equal(runtime.read().state, after, "Redo must restore exact state.");
        verifyRows(runtime, selected, expected);
      }
    }
    {
      const recalcBefore = memory(), recalcStarted = performance.now();
      const recalculated = await runtime.execute({kind: "workbook.recalculate", mode: "all"});
      const recalcMs = performance.now() - recalcStarted;
      assert.equal(recalculated.status, "committed");
      phases.push({name: "full-recalculation", editedCells: 0, affectedFormulas: formulas,
        ms: recalcMs, before: recalcBefore, after: memory(), census: census(runtime)});
    }
    const finalFingerprint = fingerprint(runtime);
    const retainedValue = firstSnapshot.cell(sheetId, {row: 0, col: cols - 1})?.value;
    assert(retainedValue && typeof retainedValue === "object");
    assert.deepEqual({...retainedValue},
      {kind: "number", value: formulaValue(base(0), cols - 1)});
    if (observation === "memory") {
      let churnMs = 0;
      for (let step = 0; step < 50; step++) {
        const selected = Array.from({length: 32}, (_, index) => index * Math.floor(rows / 32));
        const started = performance.now();
        const result = await runtime.execute({kind: "cells.write", sheetId,
          writes: selected.map(row => ({row, col: 0, input: valueInput(row, base(row) + 10_000 + step)}))});
        churnMs += performance.now() - started;
        assert.equal(result.status, "committed");
        if (result.status !== "committed") throw Error("History churn rejected.");
        histories.push(result.commit.history); snapshots.push(runtime.snapshot());
      }
      phases.push({name: "history-churn-50", editedCells: 1_600,
        affectedFormulas: 1_600 * (cols - formulaStart), ms: churnMs, census: census(runtime)});
    }
    const withHistory = observation === "memory" ? (await collect(), memory()) : undefined;
    histories.length = 0; snapshots.length = 0; firstSnapshot = undefined;
    const withoutHistory = observation === "memory" ? (await collect(), memory()) : undefined;
    console.log(JSON.stringify({representation: benchmarkRepresentation, profile, stage, observation,
      rows, cells, formulas, node: process.version, heapLimit: getHeapStatistics().heap_size_limit,
      construction, phases, initialFingerprint, finalFingerprint, withHistory, withoutHistory,
      operatingPeakRss: peakRss()}));
  } finally {runtime.dispose();}
}

async function ioExport() {
  await mkdir(output, {recursive: true});
  const runtime = makeRuntime();
  try {
    const construction = await build(runtime);
    const snapshotStarted = performance.now(), source = runtime.snapshot().document();
    const snapshotMs = performance.now() - snapshotStarted;
    assert.equal(source.sheets[sheetId]?.cells.length, cells);
    assert.equal(source.results.cells[sheetId]?.length, cells);
    assert.equal(source.results.formulaEvaluations[sheetId]?.length, formulas);
    const sourceDigest = digest(source);
    const exportStarted = performance.now(), exported = await adapter.export(source);
    const exportMs = performance.now() - exportStarted;
    assert.deepEqual(exported.diagnostics, []);
    assert(exported.bytes.byteLength > 0 && exported.bytes.byteLength <= 67_108_864);
    const jsonBytes = gunzipSync(exported.bytes).byteLength;
    assert(jsonBytes > 0 && jsonBytes <= 268_435_456);
    await writeFile(artifact, exported.bytes);
    await writeFile(metadata, JSON.stringify({sourceDigest, bytes: exported.bytes.byteLength, jsonBytes}));
    console.log(JSON.stringify({representation: benchmarkRepresentation, profile, stage,
      rows, cells, formulas, node: process.version, heapLimit: getHeapStatistics().heap_size_limit,
      construction, snapshotMs, exportMs, sourceDigest, compressedBytes: exported.bytes.byteLength,
      jsonBytes, exportPeakRss: peakRss(), finalMemory: memory()}));
  } finally {runtime.dispose();}
}

async function ioReload() {
  const [{sourceDigest, bytes: expectedBytes, jsonBytes}, bytes] = await Promise.all([
    readFile(metadata, "utf8").then(JSON.parse), readFile(artifact),
  ]);
  assert.equal(bytes.byteLength, expectedBytes);
  const prepareStarted = performance.now(), prepared = await adapter.prepareImport(bytes);
  const prepareMs = performance.now() - prepareStarted;
  assert.deepEqual(prepared.diagnostics, []);
  // The public facade calls this same transfer; keep the internal runtime here
  // so the calculated-store representation can be checked after reopen.
  const loadStarted = performance.now(), loaded = WorkbookRuntime.fromPreparedLoad(prepared.prepared, {}, onError);
  const loadMs = performance.now() - loadStarted;
  assert.equal(loaded.status, "loaded");
  if (loaded.status !== "loaded") throw Error("Reload rejected.");
  try {
    const reopened = loaded.runtime.snapshot().document();
    assert.equal(reopened.sheets[sheetId]?.cells.length, cells);
    assert.equal(reopened.results.formulaEvaluations[sheetId]?.length, formulas);
    const reopenedDigest = digest(reopened);
    assert.equal(reopenedDigest, sourceDigest);
    assert.equal(verifyRows(loaded.runtime, [0, Math.floor(rows / 2), rows - 1], new Map()),
      3 * (cols - formulaStart));
    console.log(JSON.stringify({representation: benchmarkRepresentation, profile, stage,
      rows, cells, formulas, node: process.version, heapLimit: getHeapStatistics().heap_size_limit,
      prepareMs, loadMs, sourceDigest, reopenedDigest, compressedBytes: bytes.byteLength,
      jsonBytes, reloadPeakRss: peakRss(), finalMemory: memory(), census: census(loaded.runtime)}));
  } finally {loaded.runtime.dispose();}
}

await (stage === "operating" ? operating() : stage === "io-export" ? ioExport() : ioReload());
