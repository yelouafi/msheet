import { test } from "bun:test";
import {
  captureFailure,
  clickRowHeader,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
  rightClickRowHeader,
  waitForExpression,
  waitForGridLayoutReady,
} from "./harness";
import { clickToolbarCommand } from "./smoke-test-helpers";

const captureStructuralState = `(async () => {
  const { getSpreadsheetRuntime } = await import('/src/store/spreadsheet-runtime.ts');
  const { engine, session } = getSpreadsheetRuntime();
  const sheetId = session.getState().activeSheetId;
  const tracked = engine.getNamedRange('Tracked');
  const formula = (row, col) => {
    const cell = engine.getCellData(sheetId, row, col);
    const value = cell?.value;
    return cell
      ? {
          input: cell.input,
          value: value?.kind === 'number' ? value.value : value,
        }
      : null;
  };
  return JSON.stringify({
    sourceAtRow2: formula(1, 0),
    sourceAtRow3: formula(2, 0),
    directFormulaAtRow2: formula(1, 1),
    directFormulaAtRow3: formula(2, 1),
    namedFormulaAtRow2: formula(1, 2),
    namedFormulaAtRow3: formula(2, 2),
    namedStart: tracked?.start ?? null,
    namedEnd: tracked?.end ?? null,
    mergeAtRow2: !!engine.getMergeInfo(sheetId, { row: 1, col: 3 }),
    mergeAtRow3: !!engine.getMergeInfo(sheetId, { row: 2, col: 3 }),
  });
})()`;

const baseline = JSON.stringify({
  sourceAtRow2: { input: "10", value: 10 },
  sourceAtRow3: null,
  directFormulaAtRow2: { input: "=A2*2", value: 20 },
  directFormulaAtRow3: null,
  namedFormulaAtRow2: { input: "=Tracked+1", value: 11 },
  namedFormulaAtRow3: null,
  namedStart: { row: 1, col: 0 },
  namedEnd: { row: 1, col: 0 },
  mergeAtRow2: true,
  mergeAtRow3: false,
});

const shifted = JSON.stringify({
  sourceAtRow2: null,
  sourceAtRow3: { input: "10", value: 10 },
  directFormulaAtRow2: null,
  directFormulaAtRow3: { input: "=A3*2", value: 20 },
  namedFormulaAtRow2: null,
  namedFormulaAtRow3: { input: "=Tracked+1", value: 11 },
  namedStart: { row: 2, col: 0 },
  namedEnd: { row: 2, col: 0 },
  mergeAtRow2: false,
  mergeAtRow3: true,
});

test("preserves linked references through a structural edit and history in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    await view.evaluate(`(async () => {
      const { getSpreadsheetRuntime } = await import('/src/store/spreadsheet-runtime.ts');
      const { engine, session } = getSpreadsheetRuntime();
      const sheetId = session.getState().activeSheetId;
      engine.setCellInput(sheetId, 1, 0, '10');
      engine.setCellInput(sheetId, 1, 1, '=A2*2');
      if (!engine.defineNamedRange('Tracked', {
        sheetId,
        start: { row: 1, col: 0 },
        end: { row: 1, col: 0 },
      })) {
        throw new Error('Expected named range setup to succeed');
      }
      engine.setCellInput(sheetId, 1, 2, '=Tracked+1');
      const merge = engine.mergeRange(sheetId, {
        topLeft: { row: 1, col: 3 },
        bottomRight: { row: 1, col: 4 },
      });
      if (!merge.ok || !merge.changed) {
        throw new Error('Expected merge setup to succeed');
      }
    })()`);
    await waitForExpression(view, captureStructuralState, baseline);

    await clickRowHeader(view, 1);
    await rightClickRowHeader(view, 1);
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="grid-context-menu"] [data-command-id="insert-rows-above"]') instanceof HTMLButtonElement)`,
      "true",
    );
    await view.click(
      '[data-testid="grid-context-menu"] [data-command-id="insert-rows-above"]',
    );
    await waitForExpression(view, captureStructuralState, shifted);

    await clickToolbarCommand(view, "undo");
    await waitForExpression(view, captureStructuralState, baseline);

    await clickToolbarCommand(view, "redo");
    await waitForExpression(view, captureStructuralState, shifted);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-structural-integrity-failure");
    throw new Error(
      `Bun WebView structural integrity test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);
