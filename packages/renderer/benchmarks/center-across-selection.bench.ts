import {afterAll, bench, expect} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {buildGridLayoutMetrics} from "@msheet/grid-layout";
import {buildWorkbookCanvasCells} from "../src/workbook-canvas-cell-source";

const layout = buildGridLayoutMetrics({rows: 1, cols: 16384, defaultColumnWidth: 100, defaultRowHeight: 24});
const sessions = [];
const samples = new Map<string, number[]>();
for (const owner of [false, true]) {
  const session = createWorkbookSession({rows: 1, cols: 16384}, error => {throw error;});
  sessions.push(session);
  expect((await session.execute({kind: "cells.format", sheetId: "sheet-1", writes: Array.from({length: 16384}, (_, col) =>
    ({row: 0, col, format: {align: "centerAcrossSelection" as const}}))})).status).toBe("committed");
  if (owner) expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Title"}]})).status).toBe("committed");
  const snapshot = session.snapshot();
  const name = `16384-column centre-across row ${owner ? "with" : "without"} owner`;
  const times: number[] = [];
  samples.set(name, times);
  const run = () => buildWorkbookCanvasCells(snapshot, layout, {rowStart: 0, rowEnd: 0, colStart: 128, colEnd: 143});
  const cells = run();
  expect(cells).toHaveLength(owner ? 17 : 16);
  expect(cells.filter(cell => cell.centerAcrossRun).map(cell => cell.textLayoutRect?.width)).toEqual(owner ? [25600] : []);
  bench(name, () => {
    const start = performance.now();
    run(); // New frame/source: never reuse the renderer's frame projection cache.
    times.push(performance.now() - start);
  });
}
for (const align of ["center", "centerAcrossSelection"] as const) {
  const session = createWorkbookSession({rows: 60, cols: 700}, error => {throw error;});
  sessions.push(session);
  expect((await session.execute({kind: "cells.format", sheetId: "sheet-1", writes: Array.from({length: 60}, (_, row) =>
    Array.from({length: 700}, (_, col) => ({row, col, format: {align}}))).flat()})).status).toBe("committed");
  const snapshot = session.snapshot();
  const manyRowLayout = buildGridLayoutMetrics({rows: 60, cols: 700, defaultColumnWidth: 100, defaultRowHeight: 24});
  const name = `60 x 700 empty ${align} cells, window 400–430`;
  const times: number[] = [];
  samples.set(name, times);
  const run = () => buildWorkbookCanvasCells(snapshot, manyRowLayout, {rowStart: 0, rowEnd: 59, colStart: 400, colEnd: 430});
  const cells = run();
  expect(cells).toHaveLength(1860);
  expect(cells.filter(cell => cell.centerAcrossRun)).toHaveLength(0);
  expect(cells.filter(cell => cell.displayValue !== "")).toHaveLength(0);
  bench(name, () => {
    const start = performance.now();
    run();
    times.push(performance.now() - start);
  });
}
afterAll(() => {
  for (const session of sessions) session.dispose();
  for (const [name, times] of samples) {
    times.sort((a, b) => a - b);
    const median = times[Math.floor(times.length / 2)];
    // Existing selection-observed-on-frame budget in bulk-edit-performance.test.ts.
    expect(median, name).toBeLessThan(100);
    console.info(`${name}: median ${median!.toFixed(3)} ms; frame budget 100 ms`);
  }
});
