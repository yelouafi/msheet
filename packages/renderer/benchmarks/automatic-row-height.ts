import assert from "node:assert/strict";
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookRowHeightResolver} from "../src/workbook-row-height-resolver";

const rows = Number(process.argv[2] ?? 50_000);
assert(Number.isSafeInteger(rows) && rows > 1 && rows <= 50_000);
const session = createWorkbookSession({rows: rows + 2, cols: 3}, error => {throw error;});
assert.equal((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: rows}, (_, row) => [
  {row, col: 0, input: String(row + 1)}, {row, col: 1, input: `=A${row + 1}*2`},
]).flat()})).status, "committed");
const resolveHeights = createWorkbookRowHeightResolver({
  measureText() {throw Error("Default numeric cells must not require browser text measurement.");},
  yieldExecution: () => new Promise(resolve => setTimeout(resolve, 0)),
});
let measurementMs = 0;
session.attachRowHeightResolver(async input => {
  const started = performance.now(); const result = await resolveHeights(input);
  measurementMs += performance.now() - started; return result;
});
const observations = [];
for (const [stage, row, input] of [["cold", 0, "123"], ["warm", 1, "234"]] as const) {
  measurementMs = 0; const started = performance.now();
  assert.equal((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row, col: 0, input}]})).status, "committed");
  observations.push({stage, measurementMs, commandMs: performance.now() - started});
  const value = session.snapshot().workbook.cell("sheet-1", {row, col: 1})?.value;
  assert.equal(typeof value === "object" && value?.kind, "number");
  assert.equal(typeof value === "object" && value?.kind === "number" ? value.value : undefined, Number(input) * 2);
  assert.deepEqual(Object.entries(session.snapshot().workbook.sheet("sheet-1").rowHeights), []);
}
assert.equal(session.snapshot().history.undoDepth, 3);
await session.undo(); await session.undo();
assert.equal(JSON.stringify(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.value), '{"kind":"number","value":2}');
await session.redo(); await session.redo();
assert.equal(JSON.stringify(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 1})?.value), '{"kind":"number","value":468}');
session.dispose();
console.log(JSON.stringify({bun: Bun.version, platform: process.platform, arch: process.arch, rows, formulas: rows, occupiedCells: rows * 2,
  method: "One isolated headless process. Seed before attaching the resolver; first edit populates sparse candidate caches, second edit reuses unchanged immutable subtrees. Both calculated results, absent dimension overrides, one history entry per edit and undo/redo are checked. No DOM measurement or browser responsiveness claim; individual timings are observations, not statistical bounds.", observations}));
