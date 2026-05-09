import { expect, test } from "bun:test";
import {
  captureFailure,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
  setActiveCellFromStore,
  setCellInputFromStore,
  waitForExpression,
  waitForSelection,
} from "./harness";

test("creates a table from the Create Table dialog in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await setCellInputFromStore(view, 0, 0, "Product");
    await setCellInputFromStore(view, 0, 1, "Qty");
    await setCellInputFromStore(view, 1, 0, "Tea");
    await setCellInputFromStore(view, 1, 1, "3");
    await setActiveCellFromStore(view, 1, 1);

    await view.evaluate(`(() => {
      const button = Array.from(document.querySelectorAll('button'))
        .find((candidate) => candidate.getAttribute('aria-label') === 'Create table');
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error('Missing Create table button');
      }
      button.click();
    })()`);
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="create-table-range-input"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "=$A$1:$B$2",
    );

    await view.evaluate(`(() => {
      const dialog = document.querySelector('form[aria-label="Create Table"]');
      if (!(dialog instanceof HTMLFormElement)) {
        throw new Error('Missing Create Table dialog');
      }
      const button = Array.from(dialog.querySelectorAll('button'))
        .find((candidate) => candidate.textContent?.trim() === 'OK');
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error('Missing Create Table OK button');
      }
      button.click();
    })()`);

    await waitForExpression(
      view,
      `(async () => {
        const { useSpreadsheetStore } = await import('/src/store/spreadsheet-store.ts');
        const table = Object.values(useSpreadsheetStore.getState().tables)[0];
        return table ? JSON.stringify({
          name: table.name,
          hasHeaders: table.hasHeaders,
          range: table.range,
          columns: table.columns.map((column) => column.name),
        }) : '';
      })()`,
      JSON.stringify({
        name: "Table1",
        hasHeaders: true,
        range: {
          start: { row: 0, col: 0 },
          end: { row: 1, col: 1 },
        },
        columns: ["Product", "Qty"],
      }),
    );
    await waitForSelection(view, {
      activeCell: { row: 0, col: 0 },
      ranges: [
        { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
      ],
    });
    await waitForExpression(
      view,
      `String(!document.querySelector('form[aria-label="Create Table"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "grid-root",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-create-table-failure");
    throw new Error(
      `Bun WebView Create Table test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
