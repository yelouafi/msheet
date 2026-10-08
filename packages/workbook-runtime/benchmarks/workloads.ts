import assert from "node:assert/strict";
import {execFileSync} from "node:child_process";
import {heapStats} from "bun:jsc";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommandOutcome, type WorkbookHistoryChange,
  type WorkbookSnapshot} from "../src/index";

// Run with Bun. These are correctness-checked local observations, not latency thresholds.
declare const Bun: {gc(force: boolean): void; version: string};
const count = 10_000, historyCount = 100, sheetId = "sheet-1";
const shapes = [
  {name: "dense", rows: 102, cols: 102, coordinate: (i: number) => ({row: Math.floor(i / 100), col: i % 100})},
  {name: "tall", rows: 1_000_002, cols: 4, coordinate: (i: number) => ({row: i * 100, col: 0})},
  {name: "wide", rows: 4, cols: 1_000_002, coordinate: (i: number) => ({row: 0, col: i * 100})},
  {name: "sparse", rows: 1_000_002, cols: 1_000_002, coordinate: (i: number) => ({row: i * 100, col: i * 100})},
];
function committed(result: WorkbookCommandOutcome): WorkbookHistoryChange {
  assert.equal(result.status, "committed", JSON.stringify(result.status === "rejected" ? result : {status: result.status}));
  if (result.status !== "committed") throw new Error("Benchmark operation did not commit");
  return result.commit.history;
}
async function memory() {
  for (let pass = 0; pass < 3; pass++) {
    await new Promise(resolve => setTimeout(resolve, 0));
    Bun.gc(true);
  }
  await new Promise(resolve => setTimeout(resolve, 0));
  const {heapUsed, rss} = process.memoryUsage();
  const {heapSize, extraMemorySize, objectCount} = heapStats();
  return {heapUsed, rss, jscHeapSize: heapSize, jscExtraMemorySize: extraMemorySize, objectCount};
}
async function measure<T>(operation: () => T | Promise<T>): Promise<{value: T; ms: number}> {
  const start = performance.now(), value = await operation();
  return {value, ms: performance.now() - start};
}
const selected = process.argv[2];
if (!selected) {
  console.log(JSON.stringify({bun: Bun.version, platform: process.platform, arch: process.arch, count, historyCount,
    note: "One fresh process per shape; one timing sample; assertions excluded except undo/redo commit checks; GC and event-loop turns before memory snapshots."}));
  for (const shape of shapes) execFileSync(process.execPath, [process.argv[1]!, shape.name], {stdio: "inherit", timeout: 120_000});
  process.exit(0);
}
assert(shapes.some(shape => shape.name === selected), "Unknown benchmark shape");
for (const shape of shapes.filter(shape => shape.name === selected)) {
  const runtime = createWorkbookRuntime({rows: shape.rows, cols: shape.cols}, error => {throw error;});
  const writes = Array.from({length: count}, (_, i) => ({...shape.coordinate(i), input: String(i + 1)}));
  const setup = await measure(() => runtime.execute({kind: "cells.write", sheetId, writes}));
  committed(setup.value);
  const sourceRange = {start: {row: 0, col: 0}, end: {row: shape.rows - 3, col: shape.cols - 3}};
  function verify(snapshot: WorkbookSnapshot, rowOffset: number, colOffset: number, first = 1) {
    const entries = snapshot.nonBlankCells(sheetId, [{start: {row: 0, col: 0},
      end: {row: shape.rows - 1, col: shape.cols - 1}}], count + 1);
    assert.equal(entries.length, count);
    for (let i = 0; i < count; i++) {
      const expected = shape.coordinate(i), entry = entries[i]!;
      assert.equal(entry.row, expected.row + rowOffset); assert.equal(entry.col, expected.col + colOffset);
      assert.deepEqual(snapshot.cell(sheetId, entry)?.value, {kind: "number", value: i === 0 ? first : i + 1});
    }
  }
  verify(runtime.snapshot(), 0, 0);
  const initial = runtime.snapshot();
  const read = await measure(() => initial.nonBlankCells(sheetId, [sourceRange], count + 1));
  assert.equal(read.value.length, count);
  const move = await measure(() => runtime.execute({kind: "range.move", sourceSheetId: sheetId, sourceRange,
    targetSheetId: sheetId, targetStart: {row: 1, col: 1}}));
  committed(move.value); verify(runtime.snapshot(), 1, 1); verify(initial, 0, 0);
  const splice = await measure(() => runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row",
    operation: "insert", index: 0, count: 1}));
  committed(splice.value); verify(runtime.snapshot(), 2, 1);
  const exported = await measure(() => JSON.stringify(runtime.snapshot().document()));
  const reload = await measure(() => loadWorkbookRuntime(JSON.parse(exported.value), {}, error => {throw error;}));
  assert.equal(reload.value.status, "loaded");
  if (reload.value.status !== "loaded") throw new Error("Reload failed");
  verify(reload.value.runtime.snapshot(), 2, 1);
  assert.deepEqual(reload.value.runtime.snapshot().document(), runtime.snapshot().document());
  const baseline = runtime.snapshot(), beforeHistory = await memory();
  const history: WorkbookHistoryChange[] = [], snapshots: WorkbookSnapshot[] = [];
  let editsMs = 0;
  for (let i = 0; i < historyCount; i++) {
    const edit = await measure(() => runtime.execute({kind: "cells.write", sheetId,
      writes: [{row: 2, col: 1, input: String(count + i + 1)}]}));
    editsMs += edit.ms; history.push(committed(edit.value)); snapshots.push(runtime.snapshot());
  }
  verify(runtime.snapshot(), 2, 1, count + historyCount); verify(baseline, 2, 1);
  for (let i = 0; i < historyCount; i++)
    assert.deepEqual(snapshots[i]!.cell(sheetId, {row: 2, col: 1})?.value, {kind: "number", value: count + i + 1});
  const final = runtime.snapshot().document();
  const undo = await measure(async () => {for (const change of [...history].reverse()) committed(await runtime.restore(change, "undo"));});
  assert.deepEqual(runtime.snapshot().document(), baseline.document());
  const redo = await measure(async () => {for (const change of history) committed(await runtime.restore(change, "redo"));});
  assert.deepEqual(runtime.snapshot().document(), final);
  const retainedHistory = await memory();
  history.length = 0; snapshots.length = 0;
  const releasedHistory = await memory();
  console.log(JSON.stringify({shape: shape.name, rows: shape.rows, cols: shape.cols, occupiedCells: count,
    setupMs: setup.ms, sparseRangeReadMs: read.ms, moveMs: move.ms, insertRowMs: splice.ms,
    jsonExportMs: exported.ms, jsonBytes: Buffer.byteLength(exported.value), reloadMs: reload.ms,
    singleEditMeanMs: editsMs / historyCount, undo100Ms: undo.ms, redo100Ms: redo.ms,
    memoryBytes: {beforeHistory, retainedHistory, releasedHistory}}));
}
