import { test } from "bun:test";
import {
  captureFailure,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
  origin,
  setSelection,
  waitForExpression,
} from "./harness";

async function setTextInput(view: Bun.WebView, testId: string, value: string): Promise<void> {
  await view.evaluate(`(() => {
    const input = document.querySelector('[data-testid=${JSON.stringify(testId)}]');
    if (!(input instanceof HTMLInputElement)) throw new Error('Missing ${testId}');
    const descriptor = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
    descriptor?.set?.call(input, ${JSON.stringify(value)});
    input.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
}

test("previews, validates, persists, and restores Text to Columns in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await view.evaluate(`(async () => {
      const { setCellInput } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      setCellInput(0, 0, 'Tea,"Rabat, Morocco",12');
      setCellInput(1, 0, 'Coffee,Casablanca,8');
      setCellInput(2, 4, 'keep');
    })()`);
    await setSelection(view, 0, 0, 1, 0);

    await view.click('[role="menuitem"][aria-controls="app-menu-data"]');
    await waitForExpression(
      view,
      `String(document.querySelector('[data-menu-category="data"] [data-command-id="text-to-columns"]') instanceof HTMLButtonElement)`,
      "true",
    );
    await view.click('[data-menu-category="data"] [data-command-id="text-to-columns"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="text-to-columns-dialog"] h2')?.textContent?.trim() ?? ''`,
      "Text to Columns",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="text-to-columns-preview"]')?.textContent?.includes('Rabat, Morocco') ? 'true' : 'false'`,
      "true",
    );

    await setTextInput(view, "text-to-columns-destination-anchor", "D3");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="text-to-columns-output-range"]')?.textContent?.trim() ?? ''`,
      "Sheet1!D3:F4",
    );
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="text-to-columns-apply"]')?.disabled ?? false)`,
      "true",
    );
    await view.click('[data-testid="text-to-columns-allow-overwrite"]');
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="text-to-columns-apply"]')?.disabled ?? true)`,
      "false",
    );
    await view.click('[data-testid="text-to-columns-apply"]');

    const expected = JSON.stringify({
      source: 'Tea,"Rabat, Morocco",12',
      first: "Tea",
      city: "Rabat, Morocco",
      amount: "12",
      second: "Coffee",
      selection: {
        activeCell: { row: 2, col: 3 },
        ranges: [{ start: { row: 2, col: 3 }, end: { row: 3, col: 5 } }],
      },
    });
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const { getSpreadsheetStoreDebugSnapshot } = await import('/tests/spreadsheet-store-debug.ts');
        const state = getSpreadsheetStoreDebugSnapshot();
        return JSON.stringify({
          source: getCellData(state.activeSheetId, 0, 0)?.input ?? null,
          first: getCellData(state.activeSheetId, 2, 3)?.input ?? null,
          city: getCellData(state.activeSheetId, 2, 4)?.input ?? null,
          amount: getCellData(state.activeSheetId, 2, 5)?.input ?? null,
          second: getCellData(state.activeSheetId, 3, 3)?.input ?? null,
          selection: {
            activeCell: state.selection.activeCell,
            ranges: state.selection.ranges,
          },
        });
      })()`,
      expected,
    );
    await waitForExpression(
      view,
      `localStorage.getItem('msheet-data')?.includes('Rabat, Morocco') ? 'true' : 'false'`,
      "true",
    );

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `(async () => {
        const { getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const { getSpreadsheetStoreDebugSnapshot } = await import('/tests/spreadsheet-store-debug.ts');
        const state = getSpreadsheetStoreDebugSnapshot();
        return JSON.stringify({
          first: getCellData(state.activeSheetId, 2, 3)?.input ?? null,
          city: getCellData(state.activeSheetId, 2, 4)?.input ?? null,
          amount: getCellData(state.activeSheetId, 2, 5)?.input ?? null,
        });
      })()`,
      JSON.stringify({ first: "Tea", city: "Rabat, Morocco", amount: "12" }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-text-to-columns-failure");
    throw new Error(
      `Bun WebView Text to Columns test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);
