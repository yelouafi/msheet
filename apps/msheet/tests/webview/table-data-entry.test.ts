import { test } from "bun:test";
import {
  captureFailure,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
  pressKey,
  typeIntoCellEditor,
  waitForActiveCellLabel,
  waitForExpression,
} from "./harness";

async function pastePlainText(view: Bun.WebView, text: string): Promise<void> {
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
      const { useSpreadsheetStore } = await import('/src/store/spreadsheet-store.ts');
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, 'Product');
      store.setCellInput(0, 1, 'Qty');
      store.setCellInput(0, 2, 'Amount');
      store.setCellInput(0, 3, 'Note');
      store.setCellInput(1, 0, 'Tea');
      store.setCellInput(1, 1, '2');
      store.setCellInput(1, 3, 'old');
      store.setCellInput(2, 0, 'Coffee');
      store.setCellInput(2, 1, '3');
      store.setCellInput(2, 3, 'draft');
      const result = store.createTableFromReference('A1:D3', true);
      if (!result.ok) {
        throw new Error('Failed to create table: ' + result.code);
      }
      store.setActiveCell({ row: 1, col: 2 });
      store.setCellInput(1, 2, '=[@Qty]*2');
      const table = Object.values(useSpreadsheetStore.getState().tables)[0];
      if (!table) {
        throw new Error('Missing table after setup');
      }
      if (!store.setTableTotalRow(table.id, true)) {
        throw new Error('Failed to enable total row');
      }
      if (!store.setTableColumnTotal(table.id, 2, 'sum')) {
        throw new Error('Failed to set total function');
      }
      store.setActiveCell({ row: 2, col: 3 });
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
        const { useSpreadsheetStore } = await import('/src/store/spreadsheet-store.ts');
        const state = useSpreadsheetStore.getState();
        const table = Object.values(state.tables)[0];
        return JSON.stringify({
          tableRange: table?.range ?? null,
          activeCell: state.selection.activeCell,
          amountFormula: table?.columns[2]?.calculatedFormula ?? null,
          editedNote: state.getCellData(state.activeSheetId, 2, 3)?.input ?? null,
          newAmount: state.getCellData(state.activeSheetId, 3, 2)?.input ?? null,
          totalLabel: state.getCellData(state.activeSheetId, 4, 0)?.input ?? null,
          totalFormula: state.getCellData(state.activeSheetId, 4, 2)?.input ?? null,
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
      const { useSpreadsheetStore } = await import('/src/store/spreadsheet-store.ts');
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, 'Product');
      store.setCellInput(0, 1, 'Qty');
      store.setCellInput(0, 2, 'Price');
      store.setCellInput(0, 3, 'Amount');
      store.setCellInput(1, 0, 'Tea');
      store.setCellInput(1, 1, '2');
      store.setCellInput(1, 2, '5');
      store.setCellInput(2, 0, 'Coffee');
      store.setCellInput(2, 1, '3');
      store.setCellInput(2, 2, '7');
      const result = store.createTableFromReference('A1:D3', true);
      if (!result.ok) {
        throw new Error('Failed to create table: ' + result.code);
      }
      store.setActiveCell({ row: 1, col: 3 });
      store.setCellInput(1, 3, '=[@Qty]*[@Price]');
      const table = Object.values(useSpreadsheetStore.getState().tables)[0];
      if (!table) {
        throw new Error('Missing table after setup');
      }
      store.setFilterTargetColumnCriterion(
        { kind: 'table', sheetId: store.activeSheetId, tableId: table.id },
        0,
        { type: 'equals', value: 'Tea' },
      );
      store.setActiveCell({ row: 3, col: 0 });
    })()`);

    await waitForActiveCellLabel(view, "A4");
    await pastePlainText(view, "Tea\t5\t8\nCake\t6\t9");

    await waitForExpression(
      view,
      `(async () => {
        const { useSpreadsheetStore } = await import('/src/store/spreadsheet-store.ts');
        const state = useSpreadsheetStore.getState();
        const table = Object.values(state.tables)[0];
        return JSON.stringify({
          tableRange: table?.range ?? null,
          activeCell: state.selection.activeCell,
          amountFormula: table?.columns[3]?.calculatedFormula ?? null,
          row4: {
            product: state.getCellData(state.activeSheetId, 3, 0)?.input ?? null,
            qty: state.getCellData(state.activeSheetId, 3, 1)?.input ?? null,
            price: state.getCellData(state.activeSheetId, 3, 2)?.input ?? null,
            amount: state.getCellData(state.activeSheetId, 3, 3)?.input ?? null,
          },
          row5Amount: state.getCellData(state.activeSheetId, 4, 3)?.input ?? null,
          filteredRows: state.getActiveSheet().filteredRows,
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
      const { useSpreadsheetStore } = await import('/src/store/spreadsheet-store.ts');
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, 'Product');
      store.setCellInput(0, 1, 'Amount');
      store.setCellInput(1, 0, 'Tea');
      store.setCellInput(1, 1, '10');
      store.setCellInput(2, 0, 'Coffee');
      store.setCellInput(2, 1, '20');
      const result = store.createTableFromReference('A1:B3', true);
      if (!result.ok) {
        throw new Error('Failed to create table: ' + result.code);
      }
      const table = Object.values(useSpreadsheetStore.getState().tables)[0];
      if (!table) {
        throw new Error('Missing table after setup');
      }
      if (!store.setTableTotalRow(table.id, true)) {
        throw new Error('Failed to enable total row');
      }
      if (!store.setTableColumnTotal(table.id, 1, 'sum')) {
        throw new Error('Failed to set total function');
      }
      store.setActiveCell({ row: 0, col: 2 });
    })()`);

    await waitForActiveCellLabel(view, "C1");
    await pastePlainText(view, "Tax\n=[@Amount]*0.1");

    await waitForExpression(
      view,
      `(async () => {
        const { useSpreadsheetStore } = await import('/src/store/spreadsheet-store.ts');
        const state = useSpreadsheetStore.getState();
        const table = Object.values(state.tables)[0];
        return JSON.stringify({
          tableRange: table?.range ?? null,
          showTotals: table?.showTotals ?? false,
          columns: table?.columns.map((column) => ({
            name: column.name,
            formula: column.calculatedFormula ?? null,
            total: column.total ?? null,
          })) ?? [],
          c2: state.getCellData(state.activeSheetId, 1, 2)?.input ?? null,
          c3: state.getCellData(state.activeSheetId, 2, 2)?.input ?? null,
          totalLabel: state.getCellData(state.activeSheetId, 3, 0)?.input ?? null,
          amountTotal: state.getCellData(state.activeSheetId, 3, 1)?.input ?? null,
          taxTotal: state.getCellData(state.activeSheetId, 3, 2)?.input ?? null,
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
