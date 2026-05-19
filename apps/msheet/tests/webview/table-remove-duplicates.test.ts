import { test } from "bun:test";
import {
  captureFailure,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
  waitForExpression,
} from "./harness";

test("removes table duplicates from the toolbar dialog in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await view.evaluate(`(async () => {
      const { useSpreadsheetStore } = await import('/src/store/spreadsheet-store.ts');
      const { getActiveSheet, getCellData, setCellInput } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setActiveCell, setSelection } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setTableColumnTotal } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { dispatchCreateTableCommand } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const createTableFromReference = (reference, hasHeaders) =>
        dispatchCreateTableCommand({ kind: 'createTableFromReference', reference, hasHeaders });
      setCellInput(0, 0, 'Product');
      setCellInput(0, 1, 'Qty');
      setCellInput(0, 2, 'Price');
      setCellInput(1, 0, 'Tea');
      setCellInput(1, 1, '2');
      setCellInput(1, 2, '5');
      setCellInput(2, 0, 'Coffee');
      setCellInput(2, 1, '3');
      setCellInput(2, 2, '7');
      setCellInput(3, 0, 'tea');
      setCellInput(3, 1, '2');
      setCellInput(3, 2, '9');
      setCellInput(3, 4, 'outside');
      setCellInput(4, 0, 'Mint');
      setCellInput(4, 1, '4');
      setCellInput(4, 2, '11');
      createTableFromReference('A1:C5', true);
      setActiveCell({ row: 1, col: 0 });
    })()`);

    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector('[data-testid="toolbar-table-options"]');
        return button instanceof HTMLButtonElement ? String(!button.disabled) : '';
      })()`,
      "true",
    );
    await view.evaluate(`(() => {
      const button = document.querySelector('[data-testid="toolbar-table-options"]');
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error('Missing table options button');
      }
      button.click();
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="toolbar-table-menu"]'))`,
      "true",
    );

    await view.evaluate(`(() => {
      const button = Array.from(document.querySelectorAll('[data-testid="toolbar-table-menu"] button'))
        .find((candidate) => candidate.getAttribute('aria-label') === 'Remove duplicates...');
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error('Missing Remove duplicates button');
      }
      button.click();
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="remove-duplicates-dialog"]'))`,
      "true",
    );

    await view.evaluate(`(() => {
      const dialog = document.querySelector('[data-testid="remove-duplicates-dialog"]');
      if (!(dialog instanceof HTMLElement)) {
        throw new Error('Missing Remove Duplicates dialog');
      }
      const priceCheckbox = Array.from(dialog.querySelectorAll('label'))
        .find((label) => label.textContent?.trim() === 'Price')
        ?.querySelector('input[type="checkbox"]');
      if (!(priceCheckbox instanceof HTMLInputElement)) {
        throw new Error('Missing Price checkbox');
      }
      priceCheckbox.click();
      const okButton = Array.from(dialog.querySelectorAll('button'))
        .find((button) => button.textContent?.trim() === 'OK');
      if (!(okButton instanceof HTMLButtonElement)) {
        throw new Error('Missing OK button');
      }
      okButton.click();
    })()`);

    await waitForExpression(
      view,
      `(async () => {
        const { useSpreadsheetStore } = await import('/src/store/spreadsheet-store.ts');
      const { getActiveSheet, getCellData, setCellInput } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setActiveCell, setSelection } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setTableColumnTotal } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const state = useSpreadsheetStore.getState();
        const table = Object.values(state.tables)[0];
        return JSON.stringify({
          tableRange: table?.range ?? null,
          rows: [1, 2, 3, 4].map((row) => ({
            product: getCellData(state.activeSheetId, row, 0)?.input ?? null,
            qty: getCellData(state.activeSheetId, row, 1)?.input ?? null,
            price: getCellData(state.activeSheetId, row, 2)?.input ?? null,
          })),
          outside: getCellData(state.activeSheetId, 3, 4)?.input ?? null,
          dialogOpen: !!document.querySelector('[data-testid="remove-duplicates-dialog"]'),
        });
      })()`,
      JSON.stringify({
        tableRange: {
          start: { row: 0, col: 0 },
          end: { row: 3, col: 2 },
        },
        rows: [
          { product: "Tea", qty: "2", price: "5" },
          { product: "Coffee", qty: "3", price: "7" },
          { product: "Mint", qty: "4", price: "11" },
          { product: null, qty: null, price: null },
        ],
        outside: "outside",
        dialogOpen: false,
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-table-remove-duplicates-failure");
    throw new Error(
      `Bun WebView table remove duplicates test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
