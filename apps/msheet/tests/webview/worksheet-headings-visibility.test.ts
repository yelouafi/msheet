import { expect, test } from "bun:test";
import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
  captureFailure,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
  setCellInputFromStore,
  waitForActiveCellLabel,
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
  await view.click('[data-testid="app-menu-submenu-view-show"]');
  await waitForExpression(
    view,
    `String(!!document.querySelector('[data-testid="app-menu-submenu-view-show-menu"]'))`,
    "true",
  );
}

async function clickCellAtChrome(
  view: Bun.WebView,
  row: number,
  col: number,
  rowHeaderWidth: number,
  columnHeaderHeight: number,
): Promise<void> {
  await view.evaluate(`(() => {
    const surface = document.querySelector('[data-testid="grid-viewport-canvas"]');
    if (!(surface instanceof HTMLCanvasElement)) throw new Error('Missing grid canvas');
    const rect = surface.getBoundingClientRect();
    const clientX = Math.round(rect.left + ${rowHeaderWidth} + (${col} * ${DEFAULT_COL_WIDTH}) + (${DEFAULT_COL_WIDTH} / 2));
    const clientY = Math.round(rect.top + ${columnHeaderHeight} + (${row} * ${DEFAULT_ROW_HEIGHT}) + (${DEFAULT_ROW_HEIGHT} / 2));
    const pointerInit = {
      bubbles: true,
      cancelable: true,
      clientX,
      clientY,
      button: 0,
      buttons: 1,
      pointerId: 1,
      pointerType: 'mouse',
      isPrimary: true,
    };
    surface.dispatchEvent(new PointerEvent('pointerdown', pointerInit));
    document.dispatchEvent(new PointerEvent('pointerup', { ...pointerInit, buttons: 0 }));
  })()`);
}

test("hides worksheet headings while preserving cell hit testing and focus", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await setCellInputFromStore(view, 0, 0, "heading-preserved");
    await waitForActiveCellLabel(view, "A1");
    await waitForGridLayoutReady(view);

    await clickCellAtChrome(view, 1, 1, 50, 24);
    await waitForActiveCellLabel(view, "B2");

    await openViewMenu(view);
    await waitForExpression(
      view,
      `document.querySelector('[data-command-id="view-headings"]')?.getAttribute('aria-checked') ?? ''`,
      "true",
    );
    await view.click('[data-command-id="view-headings"]');
    await waitForGridLayoutReady(view);
    await waitForExpression(
      view,
      `document.querySelector('[data-command-id="view-headings"]')?.getAttribute('aria-checked') ?? ''`,
      "",
    );
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "grid-root",
    );
    await openViewMenu(view);
    await waitForExpression(
      view,
      `document.querySelector('[data-command-id="view-headings"]')?.getAttribute('aria-checked') ?? ''`,
      "false",
    );

    await clickCellAtChrome(view, 1, 1, 0, 0);
    await waitForActiveCellLabel(view, "B2");

    const hidden = JSON.parse(await view.evaluate(`(async () => {
      const { getSpreadsheetStoreDebugSnapshot } = await import('/tests/spreadsheet-store-debug.ts');
      const settings = JSON.parse(localStorage.getItem('msheet-ui-settings') ?? '{}');
      const snapshot = getSpreadsheetStoreDebugSnapshot();
      return JSON.stringify({
        activeElement: document.activeElement?.getAttribute('data-testid') ?? '',
        cellInput: snapshot.sheets[snapshot.activeSheetId]?.cells?.['0,0']?.input ?? '',
        selection: snapshot.selection,
        showHeadings: settings.showHeadings ?? null,
      });
    })()`)) as {
      activeElement: string;
      cellInput: string;
      selection: unknown;
      showHeadings: boolean | null;
    };
    expect(hidden.activeElement).toBe("grid-root");
    expect(hidden.cellInput).toBe("heading-preserved");
    expect(hidden.selection).toEqual({
      activeCell: { row: 1, col: 1 },
      ranges: [{ start: { row: 1, col: 1 }, end: { row: 1, col: 1 } }],
    });
    expect(hidden.showHeadings).toBe(false);

    await openViewMenu(view);
    await view.click('[data-command-id="view-headings"]');
    await waitForGridLayoutReady(view);
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "grid-root",
    );
    await openViewMenu(view);
    await waitForExpression(
      view,
      `document.querySelector('[data-command-id="view-headings"]')?.getAttribute('aria-checked') ?? ''`,
      "true",
    );
    await clickCellAtChrome(view, 1, 1, 50, 24);
    await waitForActiveCellLabel(view, "B2");
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-worksheet-headings-visibility-failure");
    throw new Error(
      `Bun WebView worksheet-headings visibility test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
