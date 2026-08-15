import { expect, test } from "bun:test";
import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
  captureFailure,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
  origin,
  setActiveCellFromStore,
  setCellInputFromStore,
  waitForExpression,
  waitForSelection,
  COL_HEADER_HEIGHT,
  ROW_HEADER_WIDTH,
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
        const { getSpreadsheetStoreDebugSnapshot } = await import('/tests/spreadsheet-store-debug.ts');
      const { getActiveSheet, getCellData, setCellInput } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setActiveCell, setSelection } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setTableColumnTotal } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const table = Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0];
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
      `(() => {
        const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
        const button = document.querySelector('[data-testid="filter-header-button-0"]');
        if (!(canvas instanceof HTMLCanvasElement) || !(button instanceof HTMLButtonElement)) {
          return 'missing';
        }

        const canvasRect = canvas.getBoundingClientRect();
        const buttonRect = button.getBoundingClientRect();
        const expectedRight = canvasRect.left + ${ROW_HEADER_WIDTH + DEFAULT_COL_WIDTH} - 1;
        const expectedBottom = canvasRect.top + ${COL_HEADER_HEIGHT + DEFAULT_ROW_HEIGHT} - 1;

        return JSON.stringify({
          rightAligned: Math.abs(buttonRect.right - expectedRight) <= 1,
          bottomAligned: Math.abs(buttonRect.bottom - expectedBottom) <= 1,
        });
      })()`,
      JSON.stringify({
        rightAligned: true,
        bottomAligned: true,
      }),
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

test("restores table metadata after a real browser reload", async () => {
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
      const { dispatchToolbarTableCommand } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const createTableFromReference = (reference, hasHeaders) =>
        dispatchCreateTableCommand({ kind: 'createTableFromReference', reference, hasHeaders });
      const setTableTotalRow = (tableId, value) =>
        dispatchToolbarTableCommand({ kind: 'setTableTotalRow', tableId, value });
      const setTableStyleOptions = (tableId, options) =>
        Object.entries(options).every(([option, value]) =>
          dispatchToolbarTableCommand({ kind: 'setTableStyleOption', tableId, option, value })
        );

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
        throw new Error('Expected table creation to succeed.');
      }

      const table = Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0];
      if (!table) {
        throw new Error('Expected created table.');
      }

      setCellInput(1, 3, '=[@Qty]*[@Price]');
      setTableTotalRow(table.id, true);
      setTableColumnTotal(table.id, 3, 'sum');
      setTableStyleOptions(table.id, {
        bandedRows: false,
        bandedColumns: true,
        firstColumn: true,
        lastColumn: true,
      });
      const filterTarget = { kind: 'table', sheetId: table.sheetId, tableId: table.id };
      dispatchFilterHeaderMenuCommand({
        kind: 'sortByColumn',
        filterTarget,
        col: 1,
        order: 'desc',
      });
      dispatchFilterHeaderMenuCommand({
        kind: 'setFilterCriterion',
        filterTarget,
        col: 0,
        criterion: { type: 'equals', value: 'Coffee' },
      });
    })()`);

    await waitForExpression(
      view,
      `(() => {
        const data = JSON.parse(localStorage.getItem('msheet-data') ?? '{}');
        const table = Object.values(data.tables ?? {})[0];
        return String(
          !!table
          && table.showTotals === true
          && table.style?.bandedRows === false
          && table.style?.bandedColumns === true
          && table.columns?.[3]?.calculatedFormula === '=[@Qty]*[@Price]'
          && table.columns?.[3]?.total?.function === 'sum'
          && table.filter?.criteria?.[0]?.value === 'Coffee'
          && table.filter?.sort?.col === 1
        );
      })()`,
      "true",
      7_000,
    );

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
      "true",
    );

    await waitForExpression(
      view,
      `(async () => {
        const { getSpreadsheetStoreDebugSnapshot } = await import('/tests/spreadsheet-store-debug.ts');
      const { getActiveSheet, getCellData, setCellInput } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setActiveCell, setSelection } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setTableColumnTotal } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const state = getSpreadsheetStoreDebugSnapshot();
        const table = Object.values(state.tables)[0];
        const toolbarOptions = document.querySelector('[data-testid="toolbar-table-options"]');
        const productFilterButton = document.querySelector('[data-testid="filter-header-button-0"]');
        const qtyFilterButton = document.querySelector('[data-testid="filter-header-button-1"]');
        return table ? JSON.stringify({
          name: table.name,
          showTotals: table.showTotals === true,
          style: table.style,
          calculatedFormula: table.columns[3]?.calculatedFormula ?? null,
          total: table.columns[3]?.total ?? null,
          filter: table.filter ?? null,
          amountRow1: getCellData(state.activeSheetId, 1, 3)?.input ?? null,
          amountRow2: getCellData(state.activeSheetId, 2, 3)?.input ?? null,
          totalInput: getCellData(state.activeSheetId, 3, 3)?.input ?? null,
          filteredRows: getActiveSheet().filteredRows,
          toolbarEnabled: toolbarOptions instanceof HTMLButtonElement && !toolbarOptions.disabled,
          productFilterButton: productFilterButton instanceof HTMLElement,
          qtyHeaderSorted: qtyFilterButton instanceof HTMLElement
            ? qtyFilterButton.getAttribute('data-sorted')
            : null,
        }) : '';
      })()`,
      JSON.stringify({
        name: "Table1",
        showTotals: true,
        style: {
          showHeaderRow: true,
          showFilterButtons: true,
          bandedRows: false,
          bandedColumns: true,
          firstColumn: true,
          lastColumn: true,
        },
        calculatedFormula: "=[@Qty]*[@Price]",
        total: { function: "sum" },
        filter: {
          criteria: {
            0: { type: "equals", value: "Coffee" },
          },
          sort: { kind: "value", col: 1, order: "desc" },
        },
        amountRow1: "=[@Qty]*[@Price]",
        amountRow2: "=[@Qty]*[@Price]",
        totalInput: "=SUBTOTAL(109,[Amount])",
        filteredRows: { 2: true },
        toolbarEnabled: true,
        productFilterButton: true,
        qtyHeaderSorted: "true",
      }),
      7_000,
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-create-table-reload-failure");
    throw new Error(
      `Bun WebView Create Table reload test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
