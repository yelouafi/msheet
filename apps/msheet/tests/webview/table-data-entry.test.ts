import { test } from "bun:test";
import {
  captureFailure,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
  pressKey,
  typeIntoCellEditor,
  waitForActiveCellLabel,
  waitForExpression,
  waitForGridKeyboardClipboardReady,
} from "./harness";

async function pastePlainText(view: Bun.WebView, text: string): Promise<void> {
  await waitForGridKeyboardClipboardReady(view);
  await view.evaluate(`(() => {
    const grid = document.querySelector('[data-testid="grid-root"]');
    if (!(grid instanceof HTMLElement)) {
      throw new Error('Missing grid root');
    }

    grid.focus();
    const event = new Event('paste', {
      bubbles: true,
      cancelable: true,
    });
    Object.defineProperty(event, 'clipboardData', {
      value: {
        getData: (type) => type === 'text/plain' ? ${JSON.stringify(text)} : '',
        setData: () => {},
      },
    });
    grid.dispatchEvent(event);
  })()`);
}

test("tabs from an edited last table data cell into a new row in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await view.evaluate(`(async () => {
      const { getSpreadsheetStoreDebugSnapshot } = await import('/tests/spreadsheet-store-debug.ts');
      const { getActiveSheet, getCellData, setCellInput } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setActiveCell, setSelection } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setTableColumnTotal } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { dispatchCreateTableCommand } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { dispatchToolbarTableCommand } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const createTableFromReference = (reference, hasHeaders) =>
        dispatchCreateTableCommand({ kind: 'createTableFromReference', reference, hasHeaders });
      const setTableTotalRow = (tableId, value) =>
        dispatchToolbarTableCommand({ kind: 'setTableTotalRow', tableId, value });
      setCellInput(0, 0, 'Product');
      setCellInput(0, 1, 'Qty');
      setCellInput(0, 2, 'Amount');
      setCellInput(0, 3, 'Note');
      setCellInput(1, 0, 'Tea');
      setCellInput(1, 1, '2');
      setCellInput(1, 3, 'old');
      setCellInput(2, 0, 'Coffee');
      setCellInput(2, 1, '3');
      setCellInput(2, 3, 'draft');
      const result = createTableFromReference('A1:D3', true);
      if (!result.ok) {
        throw new Error('Failed to create table: ' + result.code);
      }
      setActiveCell({ row: 1, col: 2 });
      setCellInput(1, 2, '=[@Qty]*2');
      const table = Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0];
      if (!table) {
        throw new Error('Missing table after setup');
      }
      if (!setTableTotalRow(table.id, true)) {
        throw new Error('Failed to enable total row');
      }
      if (!setTableColumnTotal(table.id, 2, 'sum')) {
        throw new Error('Failed to set total function');
      }
      setActiveCell({ row: 2, col: 3 });
    })()`);

    await waitForActiveCellLabel(view, "D3");
    await waitForExpression(
      view,
      `(() => {
        const grid = document.querySelector('[data-testid="grid-root"]');
        if (!(grid instanceof HTMLElement)) return '';
        grid.focus();
        return document.activeElement === grid ? 'focused' : '';
      })()`,
      "focused",
    );

    await pressKey(view, "u");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Cell editor",
    );
    await typeIntoCellEditor(view, "pdated");
    await waitForExpression(
      view,
      `(() => {
        const editor = document.querySelector('textarea[aria-label="Cell editor"]');
        return editor instanceof HTMLTextAreaElement ? editor.value : '';
      })()`,
      "updated",
    );

    await pressKey(view, "Tab");
    await waitForActiveCellLabel(view, "A4");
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
          tableRange: table?.range ?? null,
          activeCell: state.selection.activeCell,
          amountFormula: table?.columns[2]?.calculatedFormula ?? null,
          editedNote: getCellData(state.activeSheetId, 2, 3)?.input ?? null,
          newAmount: getCellData(state.activeSheetId, 3, 2)?.input ?? null,
          totalLabel: getCellData(state.activeSheetId, 4, 0)?.input ?? null,
          totalFormula: getCellData(state.activeSheetId, 4, 2)?.input ?? null,
          editorOpen: !!document.querySelector('textarea[aria-label="Cell editor"]'),
        });
      })()`,
      JSON.stringify({
        tableRange: {
          start: { row: 0, col: 0 },
          end: { row: 4, col: 3 },
        },
        activeCell: { row: 3, col: 0 },
        amountFormula: "=[@Qty]*2",
        editedNote: "updated",
        newAmount: "=[@Qty]*2",
        totalLabel: "Total",
        totalFormula: "=SUBTOTAL(109,[Amount])",
        editorOpen: false,
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-table-data-entry-failure");
    throw new Error(
      `Bun WebView table data-entry test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("keeps grid keyboard focus after committing and cancelling in-cell edits", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForExpression(
      view,
      `(() => {
        const grid = document.querySelector('[data-testid="grid-root"]');
        if (!(grid instanceof HTMLElement)) return '';
        grid.focus();
        return document.activeElement === grid ? 'focused' : '';
      })()`,
      "focused",
    );

    await pressKey(view, "v");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Cell editor",
    );
    await typeIntoCellEditor(view, "alue");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "grid-root",
    );
    await waitForActiveCellLabel(view, "A2");

    await pressKey(view, "ArrowRight");
    await waitForActiveCellLabel(view, "B2");

    await pressKey(view, "d");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Cell editor",
    );
    await typeIntoCellEditor(view, "raft");
    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "grid-root",
    );

    await pressKey(view, "ArrowDown");
    await waitForActiveCellLabel(view, "B3");
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-cell-edit-focus-failure");
    throw new Error(
      `Bun WebView cell edit focus test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("pastes rows below a table through the grid paste path in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await view.evaluate(`(async () => {
      const { getSpreadsheetStoreDebugSnapshot } = await import('/tests/spreadsheet-store-debug.ts');
      const { getActiveSheet, getCellData, setCellInput } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setActiveCell, setSelection } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setTableColumnTotal } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { dispatchCreateTableCommand } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { dispatchFilterHeaderMenuCommand } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const createTableFromReference = (reference, hasHeaders) =>
        dispatchCreateTableCommand({ kind: 'createTableFromReference', reference, hasHeaders });
      setCellInput(0, 0, 'Product');
      setCellInput(0, 1, 'Qty');
      setCellInput(0, 2, 'Price');
      setCellInput(0, 3, 'Amount');
      setCellInput(1, 0, 'Tea');
      setCellInput(1, 1, '2');
      setCellInput(1, 2, '5');
      setCellInput(2, 0, 'Coffee');
      setCellInput(2, 1, '3');
      setCellInput(2, 2, '7');
      const result = createTableFromReference('A1:D3', true);
      if (!result.ok) {
        throw new Error('Failed to create table: ' + result.code);
      }
      setActiveCell({ row: 1, col: 3 });
      setCellInput(1, 3, '=[@Qty]*[@Price]');
      const table = Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0];
      if (!table) {
        throw new Error('Missing table after setup');
      }
      dispatchFilterHeaderMenuCommand({
        kind: 'setFilterCriterion',
        filterTarget: { kind: 'table', sheetId: table.sheetId, tableId: table.id },
        col: 0,
        criterion: { type: 'equals', value: 'Tea' },
      });
      setActiveCell({ row: 3, col: 0 });
    })()`);

    await waitForActiveCellLabel(view, "A4");
    await pastePlainText(view, "Tea\t5\t8\nCake\t6\t9");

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
          tableRange: table?.range ?? null,
          activeCell: state.selection.activeCell,
          amountFormula: table?.columns[3]?.calculatedFormula ?? null,
          row4: {
            product: getCellData(state.activeSheetId, 3, 0)?.input ?? null,
            qty: getCellData(state.activeSheetId, 3, 1)?.input ?? null,
            price: getCellData(state.activeSheetId, 3, 2)?.input ?? null,
            amount: getCellData(state.activeSheetId, 3, 3)?.input ?? null,
          },
          row5Amount: getCellData(state.activeSheetId, 4, 3)?.input ?? null,
          filteredRows: getActiveSheet().filteredRows,
          editorOpen: !!document.querySelector('textarea[aria-label="Cell editor"]'),
        });
      })()`,
      JSON.stringify({
        tableRange: {
          start: { row: 0, col: 0 },
          end: { row: 4, col: 3 },
        },
        activeCell: { row: 3, col: 0 },
        amountFormula: "=[@Qty]*[@Price]",
        row4: {
          product: "Tea",
          qty: "5",
          price: "8",
          amount: "=[@Qty]*[@Price]",
        },
        row5Amount: "=[@Qty]*[@Price]",
        filteredRows: { 2: true, 4: true },
        editorOpen: false,
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-table-row-paste-failure");
    throw new Error(
      `Bun WebView table row paste test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("pastes a calculated column beside a total-row table in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await view.evaluate(`(async () => {
      const { getSpreadsheetStoreDebugSnapshot } = await import('/tests/spreadsheet-store-debug.ts');
      const { getActiveSheet, getCellData, setCellInput } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setActiveCell, setSelection } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setTableColumnTotal } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { dispatchCreateTableCommand } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { dispatchToolbarTableCommand } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const createTableFromReference = (reference, hasHeaders) =>
        dispatchCreateTableCommand({ kind: 'createTableFromReference', reference, hasHeaders });
      const setTableTotalRow = (tableId, value) =>
        dispatchToolbarTableCommand({ kind: 'setTableTotalRow', tableId, value });
      setCellInput(0, 0, 'Product');
      setCellInput(0, 1, 'Amount');
      setCellInput(1, 0, 'Tea');
      setCellInput(1, 1, '10');
      setCellInput(2, 0, 'Coffee');
      setCellInput(2, 1, '20');
      const result = createTableFromReference('A1:B3', true);
      if (!result.ok) {
        throw new Error('Failed to create table: ' + result.code);
      }
      const table = Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0];
      if (!table) {
        throw new Error('Missing table after setup');
      }
      if (!setTableTotalRow(table.id, true)) {
        throw new Error('Failed to enable total row');
      }
      if (!setTableColumnTotal(table.id, 1, 'sum')) {
        throw new Error('Failed to set total function');
      }
      setActiveCell({ row: 0, col: 2 });
    })()`);

    await waitForActiveCellLabel(view, "C1");
    await pastePlainText(view, "Tax\n=[@Amount]*0.1");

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
          tableRange: table?.range ?? null,
          showTotals: table?.showTotals ?? false,
          columns: table?.columns.map((column) => ({
            name: column.name,
            formula: column.calculatedFormula ?? null,
            total: column.total ?? null,
          })) ?? [],
          c2: getCellData(state.activeSheetId, 1, 2)?.input ?? null,
          c3: getCellData(state.activeSheetId, 2, 2)?.input ?? null,
          totalLabel: getCellData(state.activeSheetId, 3, 0)?.input ?? null,
          amountTotal: getCellData(state.activeSheetId, 3, 1)?.input ?? null,
          taxTotal: getCellData(state.activeSheetId, 3, 2)?.input ?? null,
        });
      })()`,
      JSON.stringify({
        tableRange: {
          start: { row: 0, col: 0 },
          end: { row: 3, col: 2 },
        },
        showTotals: true,
        columns: [
          { name: "Product", formula: null, total: null },
          { name: "Amount", formula: null, total: { function: "sum" } },
          { name: "Tax", formula: "=[@Amount]*0.1", total: null },
        ],
        c2: "=[@Amount]*0.1",
        c3: "=[@Amount]*0.1",
        totalLabel: "Total",
        amountTotal: "=SUBTOTAL(109,[Amount])",
        taxTotal: null,
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-table-column-paste-failure");
    throw new Error(
      `Bun WebView table column paste test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
