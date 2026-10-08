import assert from "node:assert/strict";
import {execFileSync} from "node:child_process";
import {heapStats} from "bun:jsc";
import {createWorkbookRuntime, type WorkbookRuntime, type WorkbookHistoryChange} from "../src/index";

const count = Number(process.argv[2]);
const cycles = Number(process.argv[3] ?? 2);
const formulaMode = process.argv[4] ?? "original";
assert(["original", "fixed-offset", "distinct"].includes(formulaMode));
const offset = () => formulaMode === "distinct" ? generation : formulaMode === "fixed-offset" ? 1 : 0;
let generation = 0;
if (!process.argv[2]) {
  for (const population of [1_000, 10_000, 50_000]) {
    const output = execFileSync(process.execPath, [process.argv[1]!, String(population)], {encoding: "utf8", timeout: 240_000});
    console.log(output.trim());
  }
  process.exit(0);
}
assert(Number.isSafeInteger(count) && count > 0 && count <= 50_000);
assert(Number.isSafeInteger(cycles) && cycles >= 2 && cycles <= 20);
const sheetId = "sheet-1";
const observations: unknown[] = [];
const history: WorkbookHistoryChange[] = [];
const oldSnapshots: WeakRef<object>[] = [];
let runtime: WorkbookRuntime | undefined;
let runtimeRef: WeakRef<object> | undefined;
async function collect(attempts = 4) {
  // Separate jobs also release WeakRef keep-alive and resolved async frames.
  for (let attempt = 0; attempt < attempts; attempt++) {
    await new Promise(resolve => setTimeout(resolve, 0));
    Bun.gc(true);
  }
}
async function sample(stage: string) {
  await collect();
  const heap = heapStats(), memory = process.memoryUsage();
  observations.push({stage, heapSize: heap.heapSize, heapCapacity: heap.heapCapacity,
    extraMemorySize: heap.extraMemorySize, objectCount: heap.objectCount,
    objectTypeCounts: heap.objectTypeCounts, protectedObjectTypeCounts: heap.protectedObjectTypeCounts,
    heapUsed: memory.heapUsed, rss: memory.rss, historyHandles: history.length,
    reachableOldSnapshots: oldSnapshots.filter(ref => ref.deref() !== undefined).length,
    reachableRuntime: runtimeRef ? runtimeRef.deref() !== undefined : null});
}
async function seed() {
  generation++;
  runtime = createWorkbookRuntime({rows: count + 2, cols: 3}, error => {throw error;});
  runtimeRef = new WeakRef(runtime);
  const outcome = await runtime.execute({kind: "cells.write", sheetId,
    writes: Array.from({length: count}, (_, row) => [
      {row, col: 0, input: String(row + 1)}, {row, col: 1, input: `=A${row + 1}*2${formulaMode !== "original" ? `+${offset()}` : ""}`},
    ]).flat()});
  assert.equal(outcome.status, "committed");
  verify(1);
}
function verify(multiplier: number) {
  for (const row of [0, Math.floor(count / 2), count - 1]) {
    assert.deepEqual(runtime!.snapshot().cell(sheetId, {row, col: 1})?.value,
      {kind: "number", value: (row + 1) * multiplier * 2 + offset()});
  }
}
async function replaceValues(multiplier: number) {
  oldSnapshots.push(new WeakRef(runtime!.snapshot()));
  const outcome = await runtime!.execute({kind: "cells.write", sheetId,
    writes: Array.from({length: count}, (_, row) => ({row, col: 0, input: String((row + 1) * multiplier)}))});
  assert.equal(outcome.status, "committed");
  if (outcome.status !== "committed") throw Error("Expected commit");
  history.push(outcome.commit.history);
  verify(multiplier);
}
async function exerciseHistory() {
  for (let index = history.length - 1; index >= 0; index--) {
    assert.equal((await runtime!.restore(history[index]!, "undo")).status, "committed");
    verify(index + 1);
  }
  for (let index = 0; index < history.length; index++) {
    assert.equal((await runtime!.restore(history[index]!, "redo")).status, "committed");
    verify(index + 2);
  }
}
await sample("modules-loaded");
await seed();
await sample("one-live-workbook");
for (let multiplier = 2; multiplier <= 4; multiplier++) await replaceValues(multiplier);
await exerciseHistory();
await sample("three-history-handles");
history.length = 0;
await sample("history-released");
runtime!.dispose(); runtime = undefined;
await sample("runtime-disposed-and-released");
await collect(20);
await sample("released-after-extra-gc");
await seed();
await sample("second-live-workbook");
runtime!.dispose(); runtime = undefined;
await collect(20);
await sample("second-runtime-released");
for (let cycle = 3; cycle <= cycles; cycle++) {
  await seed();
  await sample(`cycle-${cycle}-live`);
  runtime!.dispose(); runtime = undefined;
  await collect(20);
  await sample(`cycle-${cycle}-released`);
}
console.log(JSON.stringify({population: count, occupiedCells: count * 2, formulas: count, cycles, formulaMode,
  platform: process.platform, arch: process.arch, bun: Bun.version,
  method: "Fresh process per population; four full GC requests separated by task boundaries per stage. No exported documents, serialized fixtures or strong retained snapshots. Three complete value-replacement commands, repeated create/dispose cycles (at least two), object-type counts at each sample, and undo/redo checked at first/middle/last formula. Optional distinct mode adds the lifecycle generation; fixed-offset adds one every cycle to control for formula shape. Heap statistics are JSC process observations, not exact workbook ownership sizes; RSS includes allocator reservations. WeakRef reachability is observed, not assumed from GC requests.",
  observations}));
