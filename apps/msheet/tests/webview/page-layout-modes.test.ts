import { expect, test } from "bun:test";
import {
  captureFailure,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
  origin,
  setCellInputFromStore,
  waitForExpression,
  waitForGridLayoutReady,
} from "./harness";

async function openViewMenu(view: Bun.WebView): Promise<void> {
  await view.click('[data-testid="app-menu-bar"] button[aria-controls="app-menu-view"]');
  await waitForExpression(
    view,
    `String(!!document.querySelector('[data-menu-category="view"]'))`,
    "true",
  );
  await view.click('[data-testid="app-menu-submenu-view-view-mode"]');
  await waitForExpression(
    view,
    `String(!!document.querySelector('[data-testid="app-menu-submenu-view-view-mode-menu"]'))`,
    "true",
  );
}

async function getGridCanvasDataUrl(view: Bun.WebView): Promise<string> {
  return String(await view.evaluate(`(() => {
    const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
    return canvas instanceof HTMLCanvasElement ? canvas.toDataURL() : '';
  })()`));
}

test("switches and persists page-layout modes without disturbing editing", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await setCellInputFromStore(view, 0, 0, "page-view-preserved");
    await setCellInputFromStore(view, 40, 9, "extent");
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const { engine, session } = runtime.getSpreadsheetRuntime();
      engine.setWorksheetPrintSettings(session.getState().activeSheetId, {
        printArea: [{
          start: { row: 0, col: 0 },
          end: { row: 11, col: 3 },
        }, {
          start: { row: 20, col: 0 },
          end: { row: 40, col: 3 },
        }],
        manualColumnBreaks: [2],
        manualRowBreaks: [5, 25],
      });
    })()`);
    await waitForGridLayoutReady(view);
    const normalCanvas = await getGridCanvasDataUrl(view);

    await openViewMenu(view);
    await waitForExpression(
      view,
      `document.querySelector('[data-command-id="view-normal"]')?.getAttribute('aria-checked') ?? ''`,
      "true",
    );
    await view.click('[data-command-id="view-page-layout"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="grid-page-view"]')?.getAttribute('data-page-view-mode') ?? ''`,
      "page-layout",
    );
    await waitForExpression(
      view,
      `String(Number(document.querySelector('[data-testid="grid-page-view"]')?.getAttribute('data-page-count') ?? '0') > 1)`,
      "true",
    );
    const pageLayoutCanvas = await getGridCanvasDataUrl(view);
    expect(pageLayoutCanvas).not.toBe(normalCanvas);

    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      commands.setActiveCell({ row: 0, col: 0 });
      commands.startEditing('page-view-preserved');
    })()`);
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Cell editor",
    );
    await openViewMenu(view);
    await view.click('[data-command-id="view-page-break-preview"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="grid-page-view"]')?.getAttribute('data-page-view-mode') ?? ''`,
      "page-break-preview",
    );
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Cell editor",
    );

    const preserved = JSON.parse(await view.evaluate(`(async () => {
      const { getSpreadsheetStoreDebugSnapshot } = await import('/tests/spreadsheet-store-debug.ts');
      const snapshot = getSpreadsheetStoreDebugSnapshot();
      const settings = JSON.parse(localStorage.getItem('msheet-ui-settings') ?? '{}');
      return JSON.stringify({
        cellInput: snapshot.sheets[snapshot.activeSheetId]?.cells?.['0,0']?.input ?? '',
        editingCell: snapshot.editingCell,
        editValue: snapshot.editValue,
        selection: snapshot.selection,
        undoDepth: snapshot.undoStack.length,
        worksheetViewMode: settings.worksheetViewMode ?? '',
      });
    })()`)) as {
      cellInput: string;
      editingCell: { row: number; col: number } | null;
      editValue: string;
      selection: unknown;
      undoDepth: number;
      worksheetViewMode: string;
    };
    expect(preserved.cellInput).toBe("page-view-preserved");
    expect(preserved.editingCell).toEqual({ row: 0, col: 0 });
    expect(preserved.editValue).toBe("page-view-preserved");
    expect(preserved.selection).toEqual({
      activeCell: { row: 0, col: 0 },
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
    });
    expect(preserved.undoDepth).toBe(0);
    expect(preserved.worksheetViewMode).toBe("page-break-preview");
    expect(await getGridCanvasDataUrl(view)).not.toBe(pageLayoutCanvas);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="grid-page-view"]')?.getAttribute('data-page-view-mode') ?? ''`,
      "page-break-preview",
    );
    await openViewMenu(view);
    await waitForExpression(
      view,
      `document.querySelector('[data-command-id="view-page-break-preview"]')?.getAttribute('aria-checked') ?? ''`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-page-layout-modes-failure");
    throw new Error(
      `Bun WebView page-layout modes test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
