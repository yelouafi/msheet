import {describe, expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

// Regression at the verified old boundary: loading shared one cumulative
// budget, so 333,333 plain cells (324,675 with one formula per row) saved but
// could not be reopened. These builds run through ordinary committed batches.
// They need ~100 s and several GB of heap, so `npm test` runs them separately
// (`test:large`, 8 GiB heap); the `.large.test.ts` suffix keeps mutation testing
// from selecting them.
const PLAIN_CELLS = 333_333, COLS = 400, BATCH = 20_000;

async function build(rows: number, cols: number, writes: Iterable<{row: number; col: number; input: string}>) {
  const runtime = createWorkbookRuntime({rows, cols}, error => {throw error;});
  let batch: {row: number; col: number; input: string}[] = [];
  const flush = async () => {
    const outcome = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: batch});
    expect(outcome.status).toBe("committed"); batch = [];
  };
  for (const write of writes) {batch.push(write); if (batch.length === BATCH) await flush();}
  if (batch.length) await flush();
  return runtime;
}

function* plainCells() {
  for (let index = 0; index < PLAIN_CELLS; index++) yield {row: Math.floor(index / COLS), col: index % COLS, input: String(index)};
}
// 162,337 rows of value + formula, plus one trailing value: 324,675 cells.
const FORMULA_ROWS = 162_337;
function* formulaCells() {
  for (let row = 0; row < FORMULA_ROWS; row++) {
    yield {row, col: 0, input: String(row)};
    yield {row, col: 1, input: `=A${row + 1}+1`};
  }
  yield {row: FORMULA_ROWS, col: 0, input: "1"};
}

/** Exports both ways from a source runtime that is released before reloading,
 * so the reload is measured against the document alone. */
async function exportBothWays(rows: number, cols: number, writes: Iterable<{row: number; col: number; input: string}>, expectedCells: number) {
  const runtime = await build(rows, cols, writes);
  const document = runtime.snapshot().document();
  expect(document.sheets["sheet-1"].cells).toHaveLength(expectedCells);
  const asyncDocument = await runtime.snapshot().documentAsync(async () => {});
  expect(asyncDocument.sheets["sheet-1"].cells).toHaveLength(expectedCells);
  expect(asyncDocument).toEqual(document);
  runtime.dispose();
  return document;
}

function expectFaithfulReload(document: Awaited<ReturnType<typeof exportBothWays>>, expectedCells: number, probe: readonly [number, number, number][]) {
  const loaded = loadWorkbookRuntime(document, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw new Error(`Reload rejected: ${JSON.stringify(loaded)}`);
  const reloaded = loaded.runtime.snapshot();
  expect(reloaded.document().sheets["sheet-1"].cells).toHaveLength(expectedCells);
  for (const [row, col, value] of probe) expect(reloaded.cell("sheet-1", {row, col})?.value).toEqual({kind: "number", value});
  expect(reloaded.document()).toEqual(document);
  loaded.runtime.dispose();
}

describe("documents beyond the old cumulative load budget", () => {
  it("exports (sync and async) and reloads 333,333 plain cells under default limits", async () => {
    const document = await exportBothWays(Math.ceil(PLAIN_CELLS / COLS), COLS, plainCells(), PLAIN_CELLS);
    expectFaithfulReload(document, PLAIN_CELLS, [[0, 0, 0], [833, 132, 333_332], [500, 7, 200_007]]);
  }, 600_000);

  it("exports (sync and async) and reloads 324,675 cells with one formula per row under default limits", async () => {
    const document = await exportBothWays(FORMULA_ROWS + 1, 2, formulaCells(), 324_675);
    expectFaithfulReload(document, 324_675, [[0, 1, 1], [100_000, 1, 100_001], [FORMULA_ROWS - 1, 1, FORMULA_ROWS]]);
  }, 600_000);
});
