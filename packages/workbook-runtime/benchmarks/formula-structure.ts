import assert from "node:assert/strict";
import {execFileSync} from "node:child_process";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommandOutcome, type WorkbookSnapshot} from "../src/index";

declare const Bun: {version: string};
const sheetId = "sheet-1";
const count = Number(process.argv[2]);
if (!process.argv[2]) {
  console.log(JSON.stringify({platform: process.platform, arch: process.arch, bun: Bun.version,
    note: "Fresh process per sample; all assertions outside timings; default calculation limits; synchronous executor."}));
  for (const population of [1_000, 10_000, 50_000]) for (let sample = 0; sample < 3; sample++) {
    const output = execFileSync(process.execPath, [process.argv[1]!, String(population)], {encoding: "utf8", timeout: 180_000});
    console.log(JSON.stringify({...JSON.parse(output), sample: sample + 1}));
  }
  process.exit(0);
}
assert(Number.isSafeInteger(count) && count > 0 && count <= 100_000);
function committed(outcome: WorkbookCommandOutcome, operation = "restore") {
  assert.equal(outcome.status, "committed", `${operation}: ${JSON.stringify(outcome)}`);
  if (outcome.status !== "committed") throw Error("Expected commit");
  return outcome.commit.history;
}
async function measure<T>(operation: () => T | Promise<T>) {
  const start = performance.now(), value = await operation();
  return {value, ms: performance.now() - start};
}
const runtime = createWorkbookRuntime({rows: count + 4, cols: 6}, error => {throw error;});
const writes = Array.from({length: count}, (_, row) => [
  {row, col: 0, input: String(row + 1)}, {row, col: 1, input: `=A${row + 1}*2`},
]).flat();
function verify(snapshot: WorkbookSnapshot, offset: number, first = 1) {
  const cells = snapshot.nonBlankCells(sheetId, [{start: {row: 0, col: 0}, end: {row: count + 3, col: 5}}], count * 2 + 1);
  assert.equal(cells.length, count * 2);
  for (let row = 0; row < count; row++) {
    const value = row === 0 ? first : row + 1;
    assert.equal(cells[row * 2]!.row, row + offset);
    assert.equal(cells[row * 2]!.col, 0);
    assert.equal(cells[row * 2 + 1]!.row, row + offset);
    assert.equal(cells[row * 2 + 1]!.col, 1);
    assert.deepEqual(snapshot.cell(sheetId, {row: row + offset, col: 0})?.value, {kind: "number", value});
    assert.deepEqual(snapshot.cell(sheetId, {row: row + offset, col: 1})?.value, {kind: "number", value: value * 2});
    assert.equal(snapshot.cell(sheetId, {row: row + offset, col: 1})?.input, `=A${row + offset + 1}*2`);
  }
}
const setup = await measure(() => runtime.execute({kind: "cells.write", sheetId, writes}));
committed(setup.value, "setup"); verify(runtime.snapshot(), 0);
const initial = runtime.snapshot();
const move = await measure(() => runtime.execute({kind: "range.move", sourceSheetId: sheetId,
  sourceRange: {start: {row: 0, col: 0}, end: {row: count - 1, col: 1}}, targetSheetId: sheetId, targetStart: {row: 1, col: 0}}));
const moveHistory = committed(move.value, "move"); verify(runtime.snapshot(), 1); verify(initial, 0);
const moved = runtime.snapshot();
const insert = await measure(() => runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1}));
const insertHistory = committed(insert.value, "insert"); verify(runtime.snapshot(), 2);
const inserted = runtime.snapshot();
const edit = await measure(() => runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 0, input: "11"}]}));
const editHistory = committed(edit.value, "edit"); verify(runtime.snapshot(), 2, 11);
const exported = await measure(() => JSON.stringify(runtime.snapshot().document()));
const reloaded = await measure(() => loadWorkbookRuntime(JSON.parse(exported.value), {}, error => {throw error;}));
assert.equal(reloaded.value.status, "loaded");
if (reloaded.value.status !== "loaded") throw Error(reloaded.value.message);
verify(reloaded.value.runtime.snapshot(), 2, 11);
assert.deepEqual(reloaded.value.runtime.snapshot().document(), runtime.snapshot().document());
const edited = runtime.snapshot();
let undoMs = 0, redoMs = 0;
for (const [history, snapshot] of [[editHistory, inserted], [insertHistory, moved], [moveHistory, initial]] as const) {
  const result = await measure(() => runtime.restore(history, "undo")); undoMs += result.ms;
  committed(result.value); assert.deepEqual(runtime.snapshot().document(), snapshot.document());
}
for (const [history, snapshot] of [[moveHistory, moved], [insertHistory, inserted], [editHistory, edited]] as const) {
  const result = await measure(() => runtime.restore(history, "redo")); redoMs += result.ms;
  committed(result.value); assert.deepEqual(runtime.snapshot().document(), snapshot.document());
}
console.log(JSON.stringify({formulas: count, occupiedCells: count * 2, setupMs: setup.ms, moveMs: move.ms,
  insertRowMs: insert.ms, incrementalEditMs: edit.ms, jsonExportMs: exported.ms, reloadMs: reloaded.ms,
  jsonBytes: Buffer.byteLength(exported.value), undoMs, redoMs, retainedRssBytes: process.memoryUsage().rss}));
