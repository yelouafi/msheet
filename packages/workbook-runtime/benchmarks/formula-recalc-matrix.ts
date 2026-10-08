import assert from "node:assert/strict";
import {WorkbookRuntime} from "../src/WorkbookRuntime";
import {readStoredCell} from "../src/internal/cell-store";
import {FORMULA_FUNCTION_PACK as logical} from "@msheet/formula-pack-logical";

// Diagnostic controls complement, rather than replace, the original large bench.
// Result, trace, projection and replay guards run outside each execute timer.
const count = Number(process.env.FORMULA_COUNT ?? 10_000);
const warmups = Number(process.env.FORMULA_WARMUPS ?? 5);
const iterations = Number(process.env.FORMULA_ITERATIONS ?? 20);
const sheetId = "sheet-1";
const shapes = ["fanout", "chain-equivalent", "chain-source", "chain-changing", "branch-same", "branch-switch", "range-disjoint"] as const;
const results = [];
for (const shape of shapes) {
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
    for (let step = 1; step <= warmups + iterations; step++) {
      const source = shape === "branch-switch" ? (step % 2 ? 0 : 1) : step + 1;
      const equivalent = shape === "chain-equivalent", changing = shape === "chain-changing";
      const input = equivalent ? step % 2 ? `=(A${mid})+1` : `=A${mid}+1`
        : changing ? `=A${mid}+${step % 2 ? 2 : 1}` : String(source);
      const editRow = equivalent || changing ? mid : 0;
      const before = runtime.read().state.calculation;
      const start = performance.now();
      const result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: editRow, col: 0, input}]});
      const ms = performance.now() - start;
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
      if (step > warmups) samples.push({ms, changedTraces, changedValues, stamped});
    }
    const times = samples.map(sample => sample.ms).sort((a, b) => a - b);
    results.push({shape, count: size, warmups, iterations, medianMs: (times[Math.floor(times.length / 2)] + times[Math.floor((times.length - 1) / 2)]) / 2,
      meanMs: times.reduce((sum, ms) => sum + ms, 0) / times.length, minMs: times[0], maxMs: times.at(-1), samples});
  } finally {runtime.dispose();}
}
console.log(JSON.stringify({runtime: process.version, platform: process.platform, arch: process.arch,
  scope: "public execute; checks outside timing; sequential single-workbook controls", results}, null, 2));
