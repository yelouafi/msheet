import { expect, test } from "bun:test";
import {
  captureFailure,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
  origin,
  setCellInputFromStore,
  waitForActiveCellLabel,
  waitForExpression,
  waitForFormulaBarValue,
  waitForGridLayoutReady,
} from "./harness";

async function openViewMenu(view: Bun.WebView): Promise<void> {
  await view.click('[data-testid="app-menu-bar"] button[aria-controls="app-menu-view"]');
  await waitForExpression(
    view,
    `String(!!document.querySelector('[data-menu-category="view"]'))`,
    "true",
  );
  await view.click('[data-testid="app-menu-submenu-view-show"]');
  await waitForExpression(
    view,
    `String(!!document.querySelector('[data-testid="app-menu-submenu-view-show-menu"]'))`,
    "true",
  );
}

test("hides and restores the formula bar without losing grid focus or layout", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await setCellInputFromStore(view, 0, 0, "=1+2");
    await waitForActiveCellLabel(view, "A1");
    await waitForFormulaBarValue(view, "=1+2");
    await waitForGridLayoutReady(view);

    const before = JSON.parse(await view.evaluate(`(async () => {
      const { getSpreadsheetStoreDebugSnapshot } = await import('/tests/spreadsheet-store-debug.ts');
      const root = document.querySelector('[data-testid="grid-root"]');
      return JSON.stringify({
        activeElement: document.activeElement?.getAttribute('data-testid') ?? '',
        gridHeight: root instanceof HTMLElement ? root.getBoundingClientRect().height : 0,
        selection: getSpreadsheetStoreDebugSnapshot().selection,
        cellInput: getSpreadsheetStoreDebugSnapshot().sheets[
          getSpreadsheetStoreDebugSnapshot().activeSheetId
        ]?.cells?.['0,0']?.input ?? '',
        undoDepth: getSpreadsheetStoreDebugSnapshot().undoStack.length,
      });
    })()`)) as {
      activeElement: string;
      gridHeight: number;
      selection: unknown;
      cellInput: string;
      undoDepth: number;
    };

    await openViewMenu(view);
    await waitForExpression(
      view,
      `document.querySelector('[data-command-id="view-formula-bar"]')?.getAttribute('aria-checked') ?? ''`,
      "true",
    );
    await view.click('[data-command-id="view-formula-bar"]');
    await waitForExpression(
      view,
      `String(!document.querySelector('textarea[aria-label="Formula bar"]'))`,
      "true",
    );
    await waitForGridLayoutReady(view);
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "grid-root",
    );

    const hidden = JSON.parse(await view.evaluate(`(async () => {
      const { getSpreadsheetStoreDebugSnapshot } = await import('/tests/spreadsheet-store-debug.ts');
      const root = document.querySelector('[data-testid="grid-root"]');
      const rawSettings = localStorage.getItem('msheet-ui-settings');
      return JSON.stringify({
        gridHeight: root instanceof HTMLElement ? root.getBoundingClientRect().height : 0,
        selection: getSpreadsheetStoreDebugSnapshot().selection,
        cellInput: getSpreadsheetStoreDebugSnapshot().sheets[
          getSpreadsheetStoreDebugSnapshot().activeSheetId
        ]?.cells?.['0,0']?.input ?? '',
        undoDepth: getSpreadsheetStoreDebugSnapshot().undoStack.length,
        showFormulaBar: rawSettings ? JSON.parse(rawSettings).showFormulaBar : null,
      });
    })()`)) as {
      gridHeight: number;
      selection: unknown;
      cellInput: string;
      undoDepth: number;
      showFormulaBar: boolean | null;
    };
    expect(hidden.gridHeight).toBeGreaterThan(before.gridHeight + 20);
    expect(hidden.selection).toEqual(before.selection);
    expect(hidden.cellInput).toBe(before.cellInput);
    expect(hidden.undoDepth).toBe(before.undoDepth);
    expect(hidden.showFormulaBar).toBe(false);

    await openViewMenu(view);
    await waitForExpression(
      view,
      `document.querySelector('[data-command-id="view-formula-bar"]')?.getAttribute('aria-checked') ?? ''`,
      "false",
    );
    await view.click('[data-command-id="view-formula-bar"]');
    await waitForFormulaBarValue(view, "=1+2");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "grid-root",
    );
    await waitForGridLayoutReady(view);
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="grid-root"]')?.getBoundingClientRect().height ?? 0)`,
      String(before.gridHeight),
    );

    await view.click('textarea[aria-label="Formula bar"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Formula bar",
    );
    await openViewMenu(view);
    await waitForExpression(
      view,
      `String(document.querySelector('[data-command-id="view-formula-bar"]')?.disabled ?? false)`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-formula-bar-visibility-failure");
    throw new Error(
      `Bun WebView formula-bar visibility test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
