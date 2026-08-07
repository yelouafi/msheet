import { expect, test } from "bun:test";
import {
  captureFailure,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
} from "./harness";

interface BulkEditPerformanceResult {
  clearMs: number;
  maxPasteMainThreadGapMs: number;
  pasteMs: number;
  pasteResponsivenessSamples: number;
  redoClearMs: number;
  storedCellsAfterClear: number;
  storedCellsAfterPaste: number;
  undoClearMs: number;
}

const VLRP_ROW_COUNT = 9_989;
const VLRP_FIELD_COUNT = 13;
const PASTE_BUDGET_MS = 1_000;
const CLEAR_BUDGET_MS = 500;
const UNDO_BUDGET_MS = 500;
const MAIN_THREAD_GAP_BUDGET_MS = 200;

test("benchmarks VLRP-scale paste, clear, undo, and redo", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({
    width: 1_000,
    height: 700,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    const serialized = await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const { engine, session } = runtime.getSpreadsheetRuntime();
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
      const measure = (run) => {
        const startedAt = performance.now();
        run();
        return performance.now() - startedAt;
      };
      let lastPasteSample = performance.now();
      let maxPasteMainThreadGapMs = 0;
      let pasteResponsivenessSamples = 0;
      const pasteSampler = setInterval(() => {
        const now = performance.now();
        maxPasteMainThreadGapMs = Math.max(
          maxPasteMainThreadGapMs,
          now - lastPasteSample,
        );
        lastPasteSample = now;
        pasteResponsivenessSamples += 1;
      }, 8);
      const pasteStartedAt = performance.now();
      await session.clipboard.pasteTextAsync(clipboardText);
      const pasteMs = performance.now() - pasteStartedAt;
      await new Promise((resolve) => setTimeout(resolve, 0));
      clearInterval(pasteSampler);
      const sheetId = session.getState().activeSheetId;
      const storedCellsAfterPaste = Object.keys(
        engine.getState().sheets[sheetId].cells,
      ).length;
      const clearMs = measure(() => session.toolbar.clearSelection());
      const storedCellsAfterClear = Object.keys(
        engine.getState().sheets[sheetId].cells,
      ).length;
      const undoClearMs = measure(() => session.undo());
      const redoClearMs = measure(() => session.redo());
      return JSON.stringify({
        clearMs,
        maxPasteMainThreadGapMs,
        pasteMs,
        pasteResponsivenessSamples,
        redoClearMs,
        storedCellsAfterClear,
        storedCellsAfterPaste,
        undoClearMs,
      });
    })()`);
    const result = JSON.parse(
      String(serialized),
    ) as BulkEditPerformanceResult;

    console.log("VLRP-scale bulk edit benchmark", result);
    expect(result.storedCellsAfterPaste).toBeGreaterThan(90_000);
    expect(result.storedCellsAfterClear).toBe(0);
    expect(result.pasteMs).toBeLessThan(PASTE_BUDGET_MS);
    expect(result.pasteResponsivenessSamples).toBeGreaterThan(2);
    expect(result.maxPasteMainThreadGapMs).toBeLessThan(MAIN_THREAD_GAP_BUDGET_MS);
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
