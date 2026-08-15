import { expect, test } from "bun:test";
import {
  captureFailure,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
} from "./harness";

interface BulkEditPerformanceResult {
  baselineInteractionP95Ms: number;
  clearMs: number;
  interactionProbeCount: number;
  keyboardInteractionChanges: number;
  maxInteractionHandlerMs: number;
  maxInteractionLatencyMs: number;
  maxInteractionPaintMs: number;
  maxPostWorkerPaintMs: number;
  maxWorkerPreparationPaintMs: number;
  maxPasteMainThreadGapMs: number;
  pasteMs: number;
  pasteResponsivenessSamples: number;
  pointerInteractionsHandled: number;
  preparedInputCount: number;
  preparedInputDictionarySize: number;
  redoClearMs: number;
  storedCellsAfterClear: number;
  storedCellsAfterPaste: number;
  undoClearMs: number;
  workerPrepareMs: number;
  pasteStages: Record<string, {
    calls: number;
    maxMs: number;
    totalMs: number;
  }>;
}

interface InteractionProbePageResult {
  changed: boolean;
  handled: boolean;
  handlerMs: number;
  kind: "keyboard" | "pointer";
  paintMs: number;
  pendingAtDispatch: boolean;
  phase: "postWorker" | "workerPreparation";
}

interface InteractionProbeSample extends InteractionProbePageResult {
  latencyMs: number;
}

const VLRP_ROW_COUNT = 9_989;
const VLRP_FIELD_COUNT = 13;
const PASTE_BUDGET_MS = 1_000;
const CLEAR_BUDGET_MS = 500;
const UNDO_BUDGET_MS = 500;
const MAIN_THREAD_GAP_BUDGET_MS = 200;
const INTERACTION_LATENCY_BUDGET_MS = 200;
const INTERACTION_HANDLER_BUDGET_MS = 16;
const INTERACTION_PAINT_BUDGET_MS = 100;

function percentile(values: number[], percentileValue: number): number {
  if (values.length === 0) return 0;
  const sorted = [...values].sort((left, right) => left - right);
  const index = Math.min(
    sorted.length - 1,
    Math.max(0, Math.ceil(sorted.length * percentileValue) - 1),
  );
  return sorted[index]!;
}

async function runInteractionProbe(
  view: Bun.WebView,
  kind: "keyboard" | "pointer",
): Promise<InteractionProbeSample> {
  const startedAt = performance.now();
  const serialized = await view.evaluate(`(() => (
    globalThis.__msheetBulkEditInteractionProbe(${JSON.stringify(kind)})
  ))()`);
  const latencyMs = performance.now() - startedAt;
  return {
    ...(JSON.parse(String(serialized)) as InteractionProbePageResult),
    latencyMs,
  };
}

test("benchmarks VLRP-scale paste, clear, undo, and redo", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({
    width: 1_000,
    height: 700,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const { engine, session } = runtime.getSpreadsheetRuntime();
      const pasteStages = {};
      const recordStage = (name, duration) => {
        const current = pasteStages[name] ?? { calls: 0, maxMs: 0, totalMs: 0 };
        current.calls += 1;
        current.maxMs = Math.max(current.maxMs, duration);
        current.totalMs += duration;
        pasteStages[name] = current;
      };
      let preparedInputCount = 0;
      let preparedInputDictionarySize = 0;
      const wrapMethod = (target, key, name = key) => {
        const original = target[key];
        target[key] = function (...args) {
          const startedAt = performance.now();
          try {
            return original.apply(this, args);
          } finally {
            recordStage(name, performance.now() - startedAt);
          }
        };
      };
      wrapMethod(engine, 'createCellRangeSnapshot', 'historySnapshot');
      wrapMethod(engine, 'ensureSheetGridSize', 'ensureGridSize');
      wrapMethod(
        session,
        'withCellRangeHistoryResult',
        'session.withCellRangeHistoryResult',
      );
      for (const key of [
        'createCellDisplayResolver',
        'createCellReadContext',
        'getActiveReferenceHighlights',
        'getCellReadModels',
        'getDocumentRevision',
        'getDocumentState',
        'getGridSize',
      ]) {
        wrapMethod(session.grid, key, 'grid.' + key);
      }
      const originalCreateTask = engine.createPreparedCellInputBatchTask;
      engine.createPreparedCellInputBatchTask = function (...args) {
        const batch = args[2];
        preparedInputCount = batch.inputIndexes.length;
        preparedInputDictionarySize = batch.inputDictionary.length;
        const createTaskStartedAt = performance.now();
        const task = originalCreateTask.apply(this, args);
        recordStage('createTask', performance.now() - createTaskStartedAt);
        const originalPrepareNext = task.prepareNext;
        task.prepareNext = function (...prepareArgs) {
          const startedAt = performance.now();
          try {
            return originalPrepareNext.apply(this, prepareArgs);
          } finally {
            recordStage('prepareChunk', performance.now() - startedAt);
          }
        };
        const originalCommit = task.commit;
        task.commit = function () {
          const startedAt = performance.now();
          try {
            return originalCommit.apply(this);
          } finally {
            recordStage('atomicCommit', performance.now() - startedAt);
          }
        };
        return task;
      };
      const description = (row) => (
        'Legal act description ' + (row % 2500) + ' '
        + 'regulatory provision and publication metadata '.repeat(18)
      );
      const rows = Array.from({ length: ${VLRP_ROW_COUNT} }, (_, row) => (
        Array.from({ length: ${VLRP_FIELD_COUNT} }, (_, col) => {
          if (row === 0) return 'Field ' + col;
          if (col === 0) return 'Act-' + row;
          if (col === 1) return ['MA', 'FR', 'EU'][row % 3];
          if (col === 2) return ['Order', 'Decree', 'Law', 'Circular'][row % 4];
          if (col === 12) return description(row);
          return (row + col) % 4 === 0 ? '' : 'Category-' + col + '-' + (row % 20);
        })
      ));
      const clipboardText = rows.map((row) => row.map((value) => (
        '"' + value.replaceAll('"', '""') + '"'
      )).join('\\t')).join('\\n');
      const benchmark = {
        engine,
        maxPasteMainThreadGapMs: 0,
        pasteMs: 0,
        pasteResponsivenessSamples: 0,
        pasteStageSnapshot: {},
        pending: true,
        pointerProbeIndex: 0,
        session,
        workerPrepareMs: 0,
        workerPrepared: false,
      };
      globalThis.__msheetBulkEditBenchmark = benchmark;
      globalThis.__msheetBulkEditInteractionProbe = async (kind) => {
        const before = session.getState().selection.activeCell;
        const pendingAtDispatch = benchmark.pending;
        const phase = benchmark.workerPrepared
          ? 'postWorker'
          : 'workerPreparation';
        const startedAt = performance.now();
        let handled = false;
        if (kind === 'keyboard') {
          const gridRoot = document.querySelector('[data-testid="grid-root"]');
          if (!(gridRoot instanceof HTMLElement)) {
            throw new Error('Missing grid root for interaction probe.');
          }
          gridRoot.focus();
          const keyboardEvent = new KeyboardEvent('keydown', {
            bubbles: true,
            cancelable: true,
            code: 'ArrowDown',
            key: 'ArrowDown',
          });
          gridRoot.dispatchEvent(keyboardEvent);
          handled = keyboardEvent.defaultPrevented;
        } else {
          const canvas = document.querySelector(
            '[data-testid="grid-viewport-canvas"]',
          );
          if (!(canvas instanceof HTMLCanvasElement)) {
            throw new Error('Missing grid canvas for interaction probe.');
          }
          const rect = canvas.getBoundingClientRect();
          const pointerProbeIndex = benchmark.pointerProbeIndex++;
          const targetCol = pointerProbeIndex % 2 === 0 ? 2 : 4;
          const targetRow = pointerProbeIndex % 2 === 0 ? 2 : 4;
          const pointerInit = {
            bubbles: true,
            button: 0,
            buttons: 1,
            cancelable: true,
            clientX: Math.round(rect.left + 50 + (targetCol * 100) + 50),
            clientY: Math.round(rect.top + 24 + (targetRow * 24) + 12),
            isPrimary: true,
            pointerId: 17,
            pointerType: 'mouse',
          };
          const pointerEvent = new PointerEvent('pointerdown', pointerInit);
          canvas.dispatchEvent(pointerEvent);
          handled = pointerEvent.defaultPrevented;
          document.dispatchEvent(new PointerEvent('pointerup', {
            ...pointerInit,
            buttons: 0,
          }));
        }
        const handlerMs = performance.now() - startedAt;
        await new Promise((resolve) => requestAnimationFrame(resolve));
        const after = session.getState().selection.activeCell;
        return JSON.stringify({
          changed: before.row !== after.row || before.col !== after.col,
          handled,
          handlerMs,
          kind,
          paintMs: performance.now() - startedAt,
          pendingAtDispatch,
          phase,
        });
      };
      const workerModule = await import(
        '/src/workers/text-paste-worker-executor.ts'
      );
      const workerExecutor = workerModule.textPasteWorkerExecutor;
      const originalWorkerPrepare = workerExecutor.prepare;
      workerExecutor.prepare = function (...args) {
        const startedAt = performance.now();
        return originalWorkerPrepare.apply(this, args).then((prepared) => {
          benchmark.workerPrepareMs = performance.now() - startedAt;
          benchmark.workerPrepared = true;
          return prepared;
        });
      };
      let lastPasteSample = performance.now();
      const pasteSampler = setInterval(() => {
        const now = performance.now();
        benchmark.maxPasteMainThreadGapMs = Math.max(
          benchmark.maxPasteMainThreadGapMs,
          now - lastPasteSample,
        );
        lastPasteSample = now;
        benchmark.pasteResponsivenessSamples += 1;
      }, 8);
      const pasteStartedAt = performance.now();
      benchmark.pastePromise = (async () => {
        await session.clipboard.pasteTextAsync(clipboardText);
        benchmark.pasteMs = performance.now() - pasteStartedAt;
        benchmark.pasteSelection = JSON.parse(JSON.stringify(
          session.getState().selection,
        ));
        await new Promise((resolve) => setTimeout(resolve, 0));
        clearInterval(pasteSampler);
        benchmark.pasteStageSnapshot = JSON.parse(JSON.stringify(pasteStages));
        benchmark.preparedInputCount = preparedInputCount;
        benchmark.preparedInputDictionarySize = preparedInputDictionarySize;
        benchmark.pending = false;
      })();
      return 'started';
    })()`);

    const interactionSamples: InteractionProbeSample[] = [];
    for (let index = 0; index < 200; index++) {
      const sample = await runInteractionProbe(
        view,
        index % 2 === 0 ? "keyboard" : "pointer",
      );
      interactionSamples.push(sample);
      if (!sample.pendingAtDispatch) break;
      await Bun.sleep(2);
    }

    const baselineSamples: InteractionProbeSample[] = [];
    for (let index = 0; index < 10; index++) {
      baselineSamples.push(await runInteractionProbe(
        view,
        index % 2 === 0 ? "keyboard" : "pointer",
      ));
    }

    const serialized = await view.evaluate(`(async () => {
      const benchmark = globalThis.__msheetBulkEditBenchmark;
      await benchmark.pastePromise;
      const { engine, session } = benchmark;
      const measure = (run) => {
        const startedAt = performance.now();
        run();
        return performance.now() - startedAt;
      };
      const sheetId = session.getState().activeSheetId;
      const storedCellsAfterPaste = Object.keys(
        engine.getState().sheets[sheetId].cells,
      ).length;
      const pastedRange = benchmark.pasteSelection.ranges[0];
      session.selection.setRange(pastedRange.start, pastedRange.end);
      const clearMs = measure(() => session.toolbar.clearSelection());
      const storedCellsAfterClear = Object.keys(
        engine.getState().sheets[sheetId].cells,
      ).length;
      const undoClearMs = measure(() => session.undo());
      const redoClearMs = measure(() => session.redo());
      return JSON.stringify({
        clearMs,
        maxPasteMainThreadGapMs: benchmark.maxPasteMainThreadGapMs,
        pasteMs: benchmark.pasteMs,
        pasteResponsivenessSamples: benchmark.pasteResponsivenessSamples,
        pasteStages: benchmark.pasteStageSnapshot,
        preparedInputCount: benchmark.preparedInputCount,
        preparedInputDictionarySize: benchmark.preparedInputDictionarySize,
        redoClearMs,
        storedCellsAfterClear,
        storedCellsAfterPaste,
        undoClearMs,
        workerPrepareMs: benchmark.workerPrepareMs,
      });
    })()`);
    const result = JSON.parse(
      String(serialized),
    ) as BulkEditPerformanceResult;
    const activeInteractionSamples = interactionSamples.filter(
      (sample) => sample.pendingAtDispatch,
    );
    result.baselineInteractionP95Ms = percentile(
      baselineSamples.map((sample) => sample.latencyMs),
      0.95,
    );
    result.interactionProbeCount = activeInteractionSamples.length;
    result.keyboardInteractionChanges = activeInteractionSamples.filter(
      (sample) => sample.kind === "keyboard" && sample.changed,
    ).length;
    result.pointerInteractionsHandled = activeInteractionSamples.filter(
      (sample) => sample.kind === "pointer" && sample.handled,
    ).length;
    result.maxInteractionHandlerMs = Math.max(
      0,
      ...activeInteractionSamples.map((sample) => sample.handlerMs),
    );
    result.maxInteractionLatencyMs = Math.max(
      0,
      ...activeInteractionSamples.map((sample) => sample.latencyMs),
    );
    result.maxInteractionPaintMs = Math.max(
      0,
      ...activeInteractionSamples.map((sample) => sample.paintMs),
    );
    result.maxPostWorkerPaintMs = Math.max(
      0,
      ...activeInteractionSamples
        .filter((sample) => sample.phase === "postWorker")
        .map((sample) => sample.paintMs),
    );
    result.maxWorkerPreparationPaintMs = Math.max(
      0,
      ...activeInteractionSamples
        .filter((sample) => sample.phase === "workerPreparation")
        .map((sample) => sample.paintMs),
    );

    console.log("VLRP-scale bulk edit benchmark", result);
    expect(result.storedCellsAfterPaste).toBeGreaterThan(90_000);
    expect(result.storedCellsAfterClear).toBe(0);
    expect(result.preparedInputDictionarySize).toBeLessThan(
      result.preparedInputCount / 4,
    );
    expect(result.pasteMs).toBeLessThan(PASTE_BUDGET_MS);
    expect(result.pasteResponsivenessSamples).toBeGreaterThan(2);
    expect(result.maxPasteMainThreadGapMs).toBeLessThan(MAIN_THREAD_GAP_BUDGET_MS);
    expect(result.interactionProbeCount).toBeGreaterThan(2);
    expect(result.keyboardInteractionChanges).toBeGreaterThan(0);
    expect(result.pointerInteractionsHandled).toBeGreaterThan(0);
    expect(result.maxInteractionLatencyMs).toBeLessThan(
      INTERACTION_LATENCY_BUDGET_MS,
    );
    expect(result.maxInteractionHandlerMs).toBeLessThan(
      INTERACTION_HANDLER_BUDGET_MS,
    );
    expect(result.maxInteractionPaintMs).toBeLessThan(
      INTERACTION_PAINT_BUDGET_MS,
    );
    expect(result.clearMs).toBeLessThan(CLEAR_BUDGET_MS);
    expect(result.undoClearMs).toBeLessThan(UNDO_BUDGET_MS);
    expect(result.redoClearMs).toBeLessThan(CLEAR_BUDGET_MS);
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "bulk-edit-performance-failure",
    );
    throw new Error(
      `Bun WebView bulk-edit performance benchmark failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);
