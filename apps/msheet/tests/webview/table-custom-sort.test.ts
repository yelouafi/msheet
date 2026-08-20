import { test } from "bun:test";
import {
  captureFailure,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
  waitForExpression,
} from "./harness";

test("sorts a table with multiple keys from the toolbar dialog in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await view.evaluate(`(async () => {
      const { getActiveSheet, getCellData, setCellInput } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setActiveCell, setSelection } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setTableColumnTotal } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { dispatchCreateTableCommand } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const createTableFromReference = (reference, hasHeaders) =>
        dispatchCreateTableCommand({ kind: 'createTableFromReference', reference, hasHeaders });
      setCellInput(0, 0, 'Region');
      setCellInput(0, 1, 'Product');
      setCellInput(0, 2, 'Qty');
      setCellInput(1, 0, 'West');
      setCellInput(1, 1, 'Tea');
      setCellInput(1, 2, '1');
      setCellInput(2, 0, 'East');
      setCellInput(2, 1, 'Pear');
      setCellInput(2, 2, '2');
      setCellInput(2, 4, 'outside');
      setCellInput(3, 0, 'East');
      setCellInput(3, 1, 'Banana');
      setCellInput(3, 2, '5');
      createTableFromReference('A1:C4', true);
      setActiveCell({ row: 1, col: 0 });
    })()`);

    await waitForExpression(
      view,
      `(() => {
        const button = Array.from(document.querySelectorAll('[data-testid="toolbar-table-options"]'))
          .find((candidate) => candidate instanceof HTMLButtonElement
            && !candidate.disabled
            && candidate.getBoundingClientRect().width > 0);
        return String(button instanceof HTMLButtonElement);
      })()`,
      "true",
    );
    await view.evaluate(`(() => {
      const button = Array.from(document.querySelectorAll('[data-testid="toolbar-table-options"]'))
        .find((candidate) => candidate instanceof HTMLButtonElement
          && !candidate.disabled
          && candidate.getBoundingClientRect().width > 0);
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
        .find((candidate) => candidate.getAttribute('aria-label') === 'Sort...');
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error('Missing Sort button');
      }
      button.click();
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="sort-table-dialog"]'))`,
      "true",
    );

    await view.evaluate(`(() => {
      const dialog = document.querySelector('[data-testid="sort-table-dialog"]');
      if (!(dialog instanceof HTMLElement)) {
        throw new Error('Missing Sort dialog');
      }
      const addLevel = Array.from(dialog.querySelectorAll('button'))
        .find((button) => button.textContent?.trim() === 'Add Level');
      if (!(addLevel instanceof HTMLButtonElement)) {
        throw new Error('Missing Add Level button');
      }
      addLevel.click();
    })()`);

    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="sort-table-dialog"] select').length)`,
      "4",
    );
    await view.evaluate(`(() => {
      const dialog = document.querySelector('[data-testid="sort-table-dialog"]');
      if (!(dialog instanceof HTMLElement)) {
        throw new Error('Missing Sort dialog');
      }
      const selects = Array.from(dialog.querySelectorAll('select'));
      const thenBy = selects[2];
      const thenOrder = selects[3];
      if (!(thenBy instanceof HTMLSelectElement) || !(thenOrder instanceof HTMLSelectElement)) {
        throw new Error('Missing second sort level controls');
      }
      thenBy.value = '2';
      thenBy.dispatchEvent(new Event('change', { bubbles: true }));
      thenOrder.value = 'desc';
      thenOrder.dispatchEvent(new Event('change', { bubbles: true }));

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
        const { getSpreadsheetStoreDebugSnapshot } = await import('/tests/spreadsheet-store-debug.ts');
      const { getActiveSheet, getCellData, setCellInput } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setActiveCell, setSelection } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setTableColumnTotal } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const state = getSpreadsheetStoreDebugSnapshot();
        const table = Object.values(state.tables)[0];
        return JSON.stringify({
          rows: [1, 2, 3].map((row) => ({
            region: getCellData(state.activeSheetId, row, 0)?.input ?? null,
            product: getCellData(state.activeSheetId, row, 1)?.input ?? null,
            qty: getCellData(state.activeSheetId, row, 2)?.input ?? null,
          })),
          outside: getCellData(state.activeSheetId, 2, 4)?.input ?? null,
          sort: table?.filter?.sort ?? null,
          dialogOpen: !!document.querySelector('[data-testid="sort-table-dialog"]'),
        });
      })()`,
      JSON.stringify({
        rows: [
          { region: "East", product: "Banana", qty: "5" },
          { region: "East", product: "Pear", qty: "2" },
          { region: "West", product: "Tea", qty: "1" },
        ],
        outside: "outside",
        sort: { kind: "value", col: 0, order: "asc" },
        dialogOpen: false,
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-table-custom-sort-failure");
    throw new Error(
      `Bun WebView table custom sort test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
