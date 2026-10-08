import assert from "node:assert/strict";
import {createWorkbookRuntime, type WorkbookRuntime} from "../src/index";

// A diagnostic control, not a memory benchmark: the live mode deliberately
// roots one workbook so the offline analyzer must find its compiled programs.
const mode = process.argv[2], output = process.argv[3];
assert(mode === "live" || mode === "released");
assert(output, "Supply a local .heapsnapshot output path");
const host = globalThis as typeof globalThis & {__liveWorkbookProbe?: WorkbookRuntime};
async function seed() {
  const runtime = createWorkbookRuntime({rows: 1000, cols: 2}, error => {throw error;});
  const result = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 1000}, (_, row) => [
    {row, col: 0, input: String(row + 1)}, {row, col: 1, input: `=A${row + 1}*2+1`},
  ]).flat()});
  assert.equal(result.status, "committed");
  for (let row = 0; row < 1000; row++) assert.deepEqual(runtime.snapshot().cell("sheet-1", {row, col: 1})?.value,
    {kind: "number", value: (row + 1) * 2 + 1});
  return runtime;
}
let runtime: WorkbookRuntime | undefined = await seed();
host.__liveWorkbookProbe = runtime;
try {
  if (mode === "released") {runtime.dispose(); runtime = undefined; delete host.__liveWorkbookProbe;}
  for (let index = 0; index < 24; index++) {await new Promise(resolve => setTimeout(resolve, 0)); Bun.gc(true);}
  await Bun.write(output, Bun.generateHeapSnapshot("v8"));
} finally {runtime?.dispose(); delete host.__liveWorkbookProbe;}
