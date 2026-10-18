import assert from "node:assert/strict";
import {CellEditor, readStoredCell} from "../../../src/internal/cell-store";
import {CellStoreBuilder} from "../../../src/internal/cell-store-builder";
import {PackedCellCodec} from "../../../src/internal/packed-cell-codec";
import type {CalculatedCell} from "../../../src/model/workbook";

type Counters = {decoded: number; recaptured: number; reused: number};
declare global {var __packedRebuildProbe: Counters | undefined;}
function finish<T>(plan: Generator<void, T>) {let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}
const rows = 100_000, codec = new PackedCellCodec<CalculatedCell>();
const builder = new CellStoreBuilder<CalculatedCell>(codec);
for (let row = 0; row < rows; row++) builder.add(row, 0, {value: {kind: "number", value: row}});
const base = finish(builder.planFinish());
for (const [name, selected] of [
  ["dispersed-32", Array.from({length: 32}, (_, index) => index * Math.floor(rows / 32))],
  ["numeric-bulk-20000", Array.from({length: 20_000}, (_, row) => row)],
] as const) {
  const results: Record<string, Counters> = {};
  for (const mode of ["baseline", "candidate"] as const) {
    const editor = new CellEditor(base, codec, mode === "candidate");
    for (const row of selected) editor.set(row, 0, {value: {kind: "number", value: row + 1_000_000}});
    const counters: Counters = {decoded: 0, recaptured: 0, reused: 0};
    globalThis.__packedRebuildProbe = counters;
    const next = finish(editor.planFinishCells());
    globalThis.__packedRebuildProbe = undefined;
    for (const row of selected) {
      const cell = readStoredCell(next, row, 0);
      assert(cell.present && cell.value.value && typeof cell.value.value === "object"
        && cell.value.value.kind === "number" && cell.value.value.value === row + 1_000_000);
    }
    const neighbor = readStoredCell(next, 1, 0);
    assert(neighbor.present && neighbor.value.value && typeof neighbor.value.value === "object"
      && neighbor.value.value.kind === "number" && neighbor.value.value.value === (selected.includes(1) ? 1_000_001 : 1));
    results[mode] = counters;
  }
  assert.equal(results.baseline.decoded, results.baseline.recaptured);
  assert.equal(results.candidate.decoded, 0);
  assert.equal(results.candidate.recaptured, 0);
  assert.equal(results.candidate.reused, results.baseline.decoded);
  console.log(JSON.stringify({workload: name, editedCells: selected.length, results}));
}
