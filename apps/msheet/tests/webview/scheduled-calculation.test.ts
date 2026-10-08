import {expect, test} from "bun:test";
import {resolve} from "node:path";
import {origin, ROOT_DIR} from "./harness";

const formulaCount = Number(process.env.MSHEET_SCHEDULING_FORMULAS ?? 4000);
if (!Number.isSafeInteger(formulaCount) || formulaCount < 4000 || formulaCount > 50000)
  throw new Error("MSHEET_SCHEDULING_FORMULAS must be an integer from 4000 to 50000.");

test("services browser tasks during scheduled calculation, structural edits, moves and writes", async () => {
  await using view = new Bun.WebView({width: 600, height: 200, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/pivot-worker.html`);
  const serialized = await view.evaluate(`(async () => {
    const {createWorkbookRuntime, loadWorkbookRuntime} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/workbook-runtime/src/index.ts');
    const {createWorkbookPreparationScheduler} = await import('/src/browser-persistence/preparation-scheduler.ts');
    const count = ${formulaCount};
    const source = createWorkbookRuntime({rows: count + 1000, cols: 5}, () => {});
    const seeded = await source.execute({kind: 'cells.write', sheetId: 'sheet-1', writes:
      Array.from({length: count}, (_, row) => ({row, col: 0, input: '=' + row + '+1'}))});
    if (seeded.status !== 'committed') throw new Error(JSON.stringify({kind: 'setup', result: seeded}));
    const hostScheduler = createWorkbookPreparationScheduler();
    let measurement = null;
    const loaded = loadWorkbookRuntime(source.snapshot().document(), {preparationScheduler: () => {
      const now = performance.now();
      if (measurement) {
        measurement.maximumCheckpointGap = Math.max(measurement.maximumCheckpointGap, now - measurement.lastCheckpoint);
        measurement.lastCheckpoint = now;
      }
      return hostScheduler();
    }}, () => {});
    source.dispose();
    if (loaded.status !== 'loaded') throw new Error(loaded.message);
    const runtime = loaded.runtime, results = [];
    try {
      for (const command of [{kind: 'workbook.recalculate', mode: 'all'},
        {kind: 'sheet.spliceAxis', sheetId: 'sheet-1', axis: 'row', operation: 'insert', index: 0, count: 1},
        {kind: 'range.move', sourceSheetId: 'sheet-1', targetSheetId: 'sheet-1',
          sourceRange: {start: {row: 1, col: 0}, end: {row: count, col: 0}}, targetStart: {row: 0, col: 1}},
        {kind: 'cells.write', sheetId: 'sheet-1', writes: Array.from({length: count}, (_, row) => ({row, col: 1, input: '=' + row + '+2'}))},
        {kind: 'range.copy', sourceSheetId: 'sheet-1', targetSheetId: 'sheet-1',
          sourceRange: {start: {row: 0, col: 1}, end: {row: count - 1, col: 1}}, targetStart: {row: 0, col: 2}},
        {kind: 'range.fill', sheetId: 'sheet-1', range: {start: {row: 0, col: 2}, end: {row: count - 1, col: 2}}, options: {kind: 'copy', direction: 'down'}},
        {kind: 'range.sort', sheetId: 'sheet-1', range: {start: {row: 0, col: 1}, end: {row: count - 1, col: 2}}, hasHeaders: false,
          keys: [{kind: 'value', col: 1, order: 'desc'}]}]) {
        const before = runtime.snapshot(), initial = JSON.stringify(before.document());
        let ticks = 0, partial = false, maximumTaskGap = 0;
        const started = performance.now();
        let lastTick = started;
        measurement = {lastCheckpoint: started, maximumCheckpointGap: 0};
        const timer = setInterval(() => {
          const now = performance.now();
          maximumTaskGap = Math.max(maximumTaskGap, now - lastTick); lastTick = now;
          ticks++; if (runtime.snapshot() !== before) partial = true;
        }, 0);
        let result, submissionElapsed;
        try {
          const pending = runtime.execute(command);
          submissionElapsed = performance.now() - started;
          result = await pending;
        } finally {clearInterval(timer);}
        const executionElapsed = performance.now() - started;
        const finalSegment = performance.now() - measurement.lastCheckpoint;
        const maximumCheckpointGap = measurement.maximumCheckpointGap;
        measurement = null;
        maximumTaskGap = Math.max(maximumTaskGap, performance.now() - lastTick);
        if (result.status !== 'committed') throw new Error(JSON.stringify({kind: command.kind, result, completed: results}));
        const after = JSON.stringify(runtime.snapshot().document());
        const value = runtime.snapshot().cell('sheet-1', {row: command.kind === 'sheet.spliceAxis' ? count : count - 1,
          col: command.kind === 'range.copy' || command.kind === 'range.fill' ? 2
            : command.kind === 'range.move' || command.kind === 'cells.write' || command.kind === 'range.sort' ? 1 : 0}).value;
        await runtime.restore(result.commit.history, 'undo');
        const undoExact = JSON.stringify(runtime.snapshot().document()) === initial;
        await runtime.restore(result.commit.history, 'redo');
        results.push({kind: command.kind, ticks, maximumTaskGap, executionElapsed, submissionElapsed, maximumCheckpointGap, finalSegment, partial, value, undoExact,
          redoExact: JSON.stringify(runtime.snapshot().document()) === after, elapsed: performance.now() - started});
      }
      return JSON.stringify(results);
    } finally {runtime.dispose();}
  })()`);
  const results = JSON.parse(String(serialized));
  if (process.env.MSHEET_REPORT_SCHEDULING) console.log(JSON.stringify({formulaCount, results}));
  for (const result of results) {
    expect(result.ticks).toBeGreaterThan(0);
    const expected = result.kind === "range.fill" || result.kind === "range.sort" ? 2
      : result.kind === "cells.write" || result.kind === "range.copy" ? formulaCount + 1 : formulaCount;
    expect(result).toMatchObject({partial: false, value: {kind: "number", value: expected}, undoExact: true, redoExact: true});
  }
}, formulaCount === 4000 ? 30_000 : 180_000);
