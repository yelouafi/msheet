import fs from "node:fs";
import {Session} from "node:inspector";
import {PerformanceObserver} from "node:perf_hooks";
import assert from "node:assert/strict";
import {WorkbookRuntime} from "msheet-source:packages/workbook-runtime/src/WorkbookRuntime.ts";
import {readStoredCell} from "msheet-source:packages/workbook-runtime/src/internal/cell-store.ts";
import {FORMULA_FUNCTION_PACK as logical} from "@msheet/formula-pack-logical";

// Diagnostic controls complement, rather than replace, the original large bench.
// Result, trace, projection and replay guards run outside each execute timer.
const count = Number(process.env.FORMULA_COUNT ?? 10_000);
const warmups = Number(process.env.FORMULA_WARMUPS ?? 5);
const iterations = Number(process.env.FORMULA_ITERATIONS ?? 20);
const sheetId = "sheet-1";
const shapes = ["fanout", "chain-equivalent", "chain-source", "chain-changing", "branch-same", "branch-switch", "range-disjoint"];
const selected = process.env.PROBE_SHAPES?.split(',') ?? ['branch-same','branch-switch'];
const results = [];
const session = new Session();session.connect();
const post = method => new Promise((resolve,reject) => session.post(method,(error,result) => error ? reject(error) : resolve(result)));
const gc=[];const observer=new PerformanceObserver(list=>{for(const entry of list.getEntries())gc.push({startMs:entry.startTime,durationMs:entry.duration,kind:entry.detail.kind});});
observer.observe({entryTypes:['gc']});
await post('Profiler.enable');
for (const shape of shapes.filter(shape => selected.includes(shape))) {
  globalThis.__calcProbe = undefined;
  const size = shape === "range-disjoint" ? Math.min(count, 1000) : count;
  const mid = Math.floor(size / 2), branch = shape.startsWith("branch");
  const runtime = new WorkbookRuntime({rows: size + 10, cols: 10, formulaFunctionPacks: [logical]}, error => {throw error;});
  try {
    const writes = [{row: 0, col: 0, input: "1"}];
    for (let row = 1; row <= size; row++) {
      if (branch) writes.push({row, col: 1, input: String(row + 1)}, {row, col: 2, input: String(row + 1)});
      writes.push({row, col: branch ? 3 : 0, input: branch ? `=IF(A1,B${row + 1},C${row + 1})`
        : shape === "range-disjoint" ? `=IF(FALSE,SUM(B2:B${size + 1}),A1+${row})`
        : shape === "fanout" ? `=A1+${row}` : `=A${row}+1`});
    }
    assert.equal((await runtime.execute({kind: "cells.write", sheetId, writes})).status, "committed");
    const samples = [];
    const profileStartBeforeMs = performance.now();
    await post("Profiler.start");
    const profileStartAfterMs = performance.now();
    for (let step = 1; step <= warmups + iterations; step++) {
      const source = shape === "branch-switch" ? (step % 2 ? 0 : 1) : step + 1;
      const equivalent = shape === "chain-equivalent", changing = shape === "chain-changing";
      const input = equivalent ? step % 2 ? `=(A${mid})+1` : `=A${mid}+1`
        : changing ? `=A${mid}+${step % 2 ? 2 : 1}` : String(source);
      const editRow = equivalent || changing ? mid : 0;
      const before = runtime.read().state.calculation;
      const probe = {phases:{},counts:{}};
      const registrationsBefore = globalThis.__ownershipProbe?.registrationCalls;
      globalThis.__calcProbe = probe;
      const start = performance.now();
      let result, end;
      try {
        result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: editRow, col: 0, input}]});
        end = performance.now();
      } finally {globalThis.__calcProbe = undefined;}
      const ms = end - start;
      const registrationsAfter = globalThis.__ownershipProbe?.registrationCalls;
      assert.equal(result.status, "committed");
      const state = runtime.read().state, calculation = state.calculation;
      let changedTraces = 0, changedValues = 0, stamped = 0;
      for (let row = 1; row <= size; row++) {
        const col = branch ? 3 : 0;
        const cell = readStoredCell(calculation.cells[sheetId], row, col);
        assert(cell.present);
        const expected = branch ? row + 1 : equivalent ? row + 1
          : changing ? row + 1 + (row >= mid && step % 2 ? 1 : 0) : row + source;
        const value = cell.value.value;
        assert(value && typeof value === "object" && value.kind === "number");
        assert.equal(value.value, expected);
        const previousCell = readStoredCell(before.cells[sheetId], row, col);
        assert(previousCell.present);
        if (cell.value !== previousCell.value) changedValues++;
        const trace = readStoredCell(calculation.dependencies[sheetId], row, col);
        const oldTrace = readStoredCell(before.dependencies[sheetId], row, col);
        assert(trace.present && oldTrace.present);
        if (trace.value !== oldTrace.value) changedTraces++;
        const stamp = readStoredCell(calculation.formulaEvaluations[sheetId], row, col);
        assert(stamp.present);
        if (row >= editRow) {assert.equal(stamp.value, state.evaluation); stamped++;}
        else {
          const oldStamp = readStoredCell(before.formulaEvaluations[sheetId], row, col);
          assert(oldStamp.present); assert.equal(stamp.value, oldStamp.value);
        }
        if (branch) assert.deepEqual(trace.value.values.map(read => ({...read})), [
          {sheet: "SHEET1", top: 0, bottom: 0, left: 0, right: 0},
          {sheet: "SHEET1", top: row, bottom: row, left: source ? 1 : 2, right: source ? 1 : 2},
        ]);
      }
      assert.equal(changedTraces, shape === "branch-switch" ? size : 0);
      assert.equal(changedValues, branch || equivalent ? 0 : changing ? size - mid + 1 : size);
      assert.equal(calculation.readIndex === before.readIndex, shape !== "branch-switch");
      if (equivalent) assert.equal(calculation.cells[sheetId], before.cells[sheetId]);
      if (step > warmups) samples.push({ms, startMs:start, endMs:end, phases:probe.phases, counts:probe.counts, budgetCharges:probe.budgetCharges, ownershipStalls:probe.ownershipStalls, registrationsBefore, registrationsAfter, changedTraces, changedValues, stamped});
    }
    const profile=await post('Profiler.stop');
    if(process.env.PROBE_PROFILE)fs.writeFileSync(process.env.PROBE_PROFILE+'-'+shape+'.cpuprofile',JSON.stringify(profile.profile));
    const times = samples.map(sample => sample.ms).sort((a, b) => a - b);
    results.push({shape, count: size, warmups, iterations, profileOrigin:{beforeMs:profileStartBeforeMs,afterMs:profileStartAfterMs,startUs:profile.profile.startTime}, medianMs: (times[Math.floor(times.length / 2)] + times[Math.floor((times.length - 1) / 2)]) / 2,
      meanMs: times.reduce((sum, ms) => sum + ms, 0) / times.length, minMs: times[0], maxMs: times.at(-1), samples});
  } finally {runtime.dispose();}
}
await new Promise(resolve=>setTimeout(resolve,10));observer.disconnect();session.disconnect();
for(const result of results)for(const sample of result.samples)sample.gc=gc.filter(event=>event.startMs>=sample.startMs&&event.startMs<sample.endMs);
const output={measuredCommit:process.env.PROBE_COMMIT??'worktree', sourceRoot:process.env.MSHEET_SOURCE_ROOT, runtime: process.version, platform: process.platform, arch: process.arch,
  ownershipTotals: globalThis.__ownershipProbe,
  scope: "public execute; checks outside timing; sequential single-workbook controls", results};
if(process.env.PROBE_OUTPUT)fs.writeFileSync(process.env.PROBE_OUTPUT,JSON.stringify(output,null,2)+"\n");
console.log(JSON.stringify({...output,results:results.map(({samples,...result})=>result)},null,2));
