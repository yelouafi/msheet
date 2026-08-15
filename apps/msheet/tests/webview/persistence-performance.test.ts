import { expect, test } from "bun:test";
import {
  captureFailure,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
  origin,
  waitForExpression,
} from "./harness";

interface PersistencePerformanceResult {
  autosaveMs: number;
  autosaveResponsivenessSamples: number;
  maxAutosaveMainThreadGapMs: number;
  restoredCells: number;
  saveState: string;
}

const VLRP_ROW_COUNT = 9_989;
const VLRP_FIELD_COUNT = 13;
const AUTOSAVE_BUDGET_MS = 1_500;
const MAIN_THREAD_GAP_BUDGET_MS = 75;

test("keeps VLRP-scale autosave responsive and restores it from IndexedDB", async () => {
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
      const persistence = await import('/src/store/persistence.ts');
      const feedback = await import('/src/ui-feedback.ts');
      const { session } = runtime.getSpreadsheetRuntime();
      const rows = Array.from({ length: ${VLRP_ROW_COUNT} }, (_, row) => (
        Array.from({ length: ${VLRP_FIELD_COUNT} }, (_, col) => {
          if (row === 0) return 'Field ' + col;
          if (col === 0) return 'Act-' + row;
          if (col === 1) return ['MA', 'FR', 'EU'][row % 3];
          if (col === 2) return ['Order', 'Decree', 'Law', 'Circular'][row % 4];
          if (col === 12) return 'Legal act description ' + (row % 2500) + ' '
            + 'regulatory provision and publication metadata '.repeat(18);
          return (row + col) % 4 === 0 ? '' : 'Category-' + col + '-' + (row % 20);
        })
      ));
      const clipboardText = rows.map((row) => row.map((value) => (
        '"' + value.replaceAll('"', '""') + '"'
      )).join('\\t')).join('\\n');
      await session.clipboard.pasteTextAsync(clipboardText);

      let lastSample = performance.now();
      let maxAutosaveMainThreadGapMs = 0;
      let autosaveResponsivenessSamples = 0;
      const sampler = setInterval(() => {
        const now = performance.now();
        maxAutosaveMainThreadGapMs = Math.max(
          maxAutosaveMainThreadGapMs,
          now - lastSample,
        );
        lastSample = now;
        autosaveResponsivenessSamples += 1;
      }, 8);
      const autosaveStartedAt = performance.now();
      await persistence.waitForPersistenceIdle();
      const autosaveMs = performance.now() - autosaveStartedAt;
      await new Promise((resolve) => setTimeout(resolve, 0));
      clearInterval(sampler);

      const restored = await persistence.loadBrowserState();
      const sheetId = restored?.sheetOrder[0];
      return JSON.stringify({
        autosaveMs,
        autosaveResponsivenessSamples,
        maxAutosaveMainThreadGapMs,
        restoredCells: sheetId
          ? Object.keys(restored?.sheets[sheetId]?.cells ?? {}).length
          : 0,
        saveState: feedback.getWorkbookSaveState(),
      });
    })()`);
    const result = JSON.parse(String(serialized)) as PersistencePerformanceResult;

    console.log("VLRP-scale persistence benchmark", result);
    expect(result.saveState).toBe("saved");
    expect(result.restoredCells).toBeGreaterThan(90_000);
    expect(result.autosaveMs).toBeLessThan(AUTOSAVE_BUDGET_MS);
    expect(result.autosaveResponsivenessSamples).toBeGreaterThan(10);
    expect(result.maxAutosaveMainThreadGapMs).toBeLessThan(MAIN_THREAD_GAP_BUDGET_MS);

    await view.navigate(origin);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
      "true",
      10_000,
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const { engine, session } = runtime.getSpreadsheetRuntime();
        const sheetId = session.getState().activeSheetId;
        return engine.getCellData(sheetId, ${VLRP_ROW_COUNT - 1}, 0)?.input ?? '';
      })()`,
      `Act-${VLRP_ROW_COUNT - 1}`,
      10_000,
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "persistence-performance-failure",
    );
    throw new Error(
      `Bun WebView persistence benchmark failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("migrates the legacy localStorage recovery snapshot without deleting it", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({
    width: 1_000,
    height: 700,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await view.evaluate(`(() => {
      localStorage.setItem('msheet-data', JSON.stringify({
        sheets: {
          legacy_sheet: {
            id: 'legacy_sheet',
            name: 'Legacy',
            cells: {
              '0,0': { input: 'Migrated', value: 'Migrated' },
            },
            borderEdges: {},
            merges: {},
            columnWidths: {},
            rowHeights: {},
          },
        },
        sheetOrder: ['legacy_sheet'],
        namedRanges: {},
        tables: {},
      }));
    })()`);

    await view.navigate(origin);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const { engine } = runtime.getSpreadsheetRuntime();
        return engine.getCellData('legacy_sheet', 0, 0)?.input ?? '';
      })()`,
      "Migrated",
      10_000,
    );
    await waitForExpression(
      view,
      `String(localStorage.getItem('msheet-data') !== null)`,
      "true",
    );

    await view.evaluate(`localStorage.removeItem('msheet-data')`);
    await view.navigate(origin);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const { engine } = runtime.getSpreadsheetRuntime();
        return engine.getCellData('legacy_sheet', 0, 0)?.input ?? '';
      })()`,
      "Migrated",
      10_000,
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "persistence-migration-failure",
    );
    throw new Error(
      `Bun WebView persistence migration failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);
