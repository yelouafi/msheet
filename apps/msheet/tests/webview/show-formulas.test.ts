import { expect, test } from "bun:test";
import {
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

async function getGridCanvasDataUrl(view: Bun.WebView): Promise<string> {
  return String(await view.evaluate(`(() => {
    const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
    return canvas instanceof HTMLCanvasElement ? canvas.toDataURL() : '';
  })()`));
}

test("shows formula inputs in cells without changing workbook data", async () => {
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
    await waitForGridLayoutReady(view);
    const valuesCanvas = await getGridCanvasDataUrl(view);

    await openViewMenu(view);
    await waitForExpression(
      view,
      `document.querySelector('[data-command-id="view-formulas"]')?.getAttribute('aria-checked') ?? ''`,
      "false",
    );
    await view.click('[data-command-id="view-formulas"]');
    await waitForGridLayoutReady(view);
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "grid-root",
    );
    const formulasCanvas = await getGridCanvasDataUrl(view);
    expect(formulasCanvas).not.toBe(valuesCanvas);

    const shown = JSON.parse(await view.evaluate(`(async () => {
      const { getSpreadsheetStoreDebugSnapshot } = await import('/tests/spreadsheet-store-debug.ts');
      const snapshot = getSpreadsheetStoreDebugSnapshot();
      const settings = JSON.parse(localStorage.getItem('msheet-ui-settings') ?? '{}');
      const rawValue = snapshot.sheets[snapshot.activeSheetId]?.cells?.['0,0']?.value;
      return JSON.stringify({
        activeElement: document.activeElement?.getAttribute('data-testid') ?? '',
        cellInput: snapshot.sheets[snapshot.activeSheetId]?.cells?.['0,0']?.input ?? '',
        cellValue: rawValue && typeof rawValue === 'object' && 'value' in rawValue
          ? rawValue.value
          : rawValue ?? null,
        showFormulas: settings.showFormulas ?? null,
      });
    })()`)) as {
      activeElement: string;
      cellInput: string;
      cellValue: unknown;
      showFormulas: boolean | null;
    };
    expect(shown.activeElement).toBe("grid-root");
    expect(shown.cellInput).toBe("=1+2");
    expect(shown.cellValue).toBe(3);
    expect(shown.showFormulas).toBe(true);

    await openViewMenu(view);
    await waitForExpression(
      view,
      `document.querySelector('[data-command-id="view-formulas"]')?.getAttribute('aria-checked') ?? ''`,
      "true",
    );

    await view.click('[data-command-id="view-formulas"]');
    await waitForGridLayoutReady(view);
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "grid-root",
    );
    await openViewMenu(view);
    await waitForExpression(
      view,
      `document.querySelector('[data-command-id="view-formulas"]')?.getAttribute('aria-checked') ?? ''`,
      "false",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-show-formulas-failure");
    throw new Error(
      `Bun WebView Show Formulas test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
