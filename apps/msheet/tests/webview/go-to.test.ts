import { test } from "bun:test";
import {
  captureFailure,
  clearSpreadsheetStorage,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
  openGoToSpecialDialog,
  origin,
  setActiveCellFromStore,
  setCellInputFromStore,
  setSelection,
  submitGoToSpecialKind,
  submitGoToSpecialKindWithValueTypes,
  submitGoToTarget,
  waitForExpression,
  waitForGoToError,
  waitForSelection,
} from "./harness";

test("navigates references and named ranges from Go To in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);

    await submitGoToTarget(view, "D5");
    await waitForSelection(view, {
      activeCell: { row: 4, col: 3 },
      ranges: [
        { start: { row: 4, col: 3 }, end: { row: 4, col: 3 } },
      ],
    });
    await waitForExpression(
      view,
      `String(!document.querySelector('form[aria-label="Go To"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "grid-root",
    );

    await setSelection(view, 1, 1, 2, 2);
    await view.evaluate(`(async () => {
      const { defineNamedRange, getActiveSheet, getCellData, setCellInput } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setActiveCell, setSelection } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setTableColumnTotal } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      if (!defineNamedRange('Block')) {
        throw new Error('Unable to define Block named range');
      }
      setActiveCell({ row: 0, col: 0 });
    })()`);

    await submitGoToTarget(view, "block");
    await waitForSelection(view, {
      activeCell: { row: 1, col: 1 },
      ranges: [
        { start: { row: 1, col: 1 }, end: { row: 2, col: 2 } },
      ],
    });
    await clearSpreadsheetStorage(view);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-go-to-reference-failure");
    throw new Error(
      `Bun WebView Go To reference test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("shows Go To errors without moving the current selection in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  const initialSelection = {
    activeCell: { row: 1, col: 1 },
    ranges: [
      { start: { row: 1, col: 1 }, end: { row: 2, col: 2 } },
    ],
  };

  try {
    await navigateEnglishSpreadsheet(view);
    await setCellInputFromStore(view, 0, 0, "10");
    await setSelection(view, 1, 1, 2, 2);

    await submitGoToTarget(view, "A999999");
    await waitForGoToError(view, "That reference is not valid for this workbook.");
    await waitForSelection(view, initialSelection);
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('form[aria-label="Go To"] input');
        return String(input instanceof HTMLInputElement && input.getAttribute('aria-invalid') === 'true');
      })()`,
      "true",
    );

    await submitGoToTarget(view, "MissingName");
    await waitForGoToError(view, "No matching reference or named range.");
    await waitForSelection(view, initialSelection);

    await submitGoToSpecialKind(view, "formulas");
    await waitForGoToError(view, "No matching cells found.");
    await waitForSelection(view, initialSelection);

    await clearSpreadsheetStorage(view);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-go-to-errors-failure");
    throw new Error(
      `Bun WebView Go To error UX test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("keeps unsupported Go To Special entries disabled in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await openGoToSpecialDialog(view);
    await waitForExpression(
      view,
      `(() => {
        const disabled = [
          'comments',
          'precedents',
          'dependents',
          'objects',
          'currentArray',
          'conditionalFormats',
          'rowDifferences',
          'columnDifferences',
        ].every((kind) => {
          const input = document.querySelector(\`#go-to-special-\${kind}\`);
          return input instanceof HTMLInputElement && input.disabled;
        });
        const enabled = [
          'constants',
          'formulas',
          'lastCell',
          'blanks',
          'visibleCellsOnly',
          'currentRegion',
          'dataValidation',
        ].every((kind) => {
          const input = document.querySelector(\`#go-to-special-\${kind}\`);
          return input instanceof HTMLInputElement && !input.disabled;
        });
        return String(disabled && enabled);
      })()`,
      "true",
    );
    await clearSpreadsheetStorage(view);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-go-to-special-disabled-failure");
    throw new Error(
      `Bun WebView Go To Special disabled entries test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("selects current region and last cell from Go To Special in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await setCellInputFromStore(view, 0, 0, "Region");
    await setCellInputFromStore(view, 0, 1, "Value");
    await setCellInputFromStore(view, 1, 0, "North");
    await setCellInputFromStore(view, 1, 1, "10");
    await setCellInputFromStore(view, 6, 3, "Tail");
    await setActiveCellFromStore(view, 1, 1);

    await submitGoToSpecialKind(view, "currentRegion");
    await waitForSelection(view, {
      activeCell: { row: 0, col: 0 },
      ranges: [
        { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
      ],
    });

    await submitGoToSpecialKind(view, "lastCell");
    await waitForSelection(view, {
      activeCell: { row: 6, col: 3 },
      ranges: [
        { start: { row: 6, col: 3 }, end: { row: 6, col: 3 } },
      ],
    });
    await clearSpreadsheetStorage(view);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-go-to-current-region-last-cell-failure");
    throw new Error(
      `Bun WebView Go To current region/last cell test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("selects blanks, constants, and formulas from Go To Special in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await setCellInputFromStore(view, 0, 0, "10");
    await setCellInputFromStore(view, 0, 1, "=A1+5");
    await setCellInputFromStore(view, 0, 2, "=UNKNOWN()");
    await setCellInputFromStore(view, 1, 1, "text");

    await setSelection(view, 0, 0, 1, 2);
    await submitGoToSpecialKind(view, "blanks");
    await waitForSelection(view, {
      activeCell: { row: 1, col: 0 },
      ranges: [
        { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } },
        { start: { row: 1, col: 2 }, end: { row: 1, col: 2 } },
      ],
    });

    await setSelection(view, 0, 0, 1, 2);
    await submitGoToSpecialKind(view, "constants");
    await waitForSelection(view, {
      activeCell: { row: 0, col: 0 },
      ranges: [
        { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
        { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
      ],
    });

    await setSelection(view, 0, 0, 1, 2);
    await submitGoToSpecialKind(view, "formulas");
    await waitForSelection(view, {
      activeCell: { row: 0, col: 1 },
      ranges: [
        { start: { row: 0, col: 1 }, end: { row: 0, col: 2 } },
      ],
    });
    await clearSpreadsheetStorage(view);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-go-to-special-predicates-failure");
    throw new Error(
      `Bun WebView Go To Special predicate test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("selects coalesced data-validation ranges from Go To Special in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await view.evaluate(`(async () => {
      const { engine, session } = await import('/src/store/spreadsheet-runtime.ts');
      const sheetId = session.getState().activeSheetId;
      engine.addListDataValidationRule(sheetId, {
        ranges: [
          { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
          { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
        ],
        values: ['North', 'South'],
      });
      engine.addBooleanDataValidationRule(sheetId, {
        ranges: [{ start: { row: 1, col: 4 }, end: { row: 2, col: 4 } }],
      });
    })()`);
    await setActiveCellFromStore(view, 0, 0);

    await submitGoToSpecialKind(view, "dataValidation");
    await waitForSelection(view, {
      activeCell: { row: 1, col: 1 },
      ranges: [
        { start: { row: 1, col: 1 }, end: { row: 2, col: 2 } },
        { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
      ],
    });
    await clearSpreadsheetStorage(view);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-go-to-data-validation-failure");
    throw new Error(
      `Bun WebView Go To Special data-validation test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("filters Go To Special constants and formulas by value type in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await setCellInputFromStore(view, 0, 0, "10");
    await setCellInputFromStore(view, 0, 1, "text");
    await setCellInputFromStore(view, 0, 2, "TRUE");
    await setCellInputFromStore(view, 0, 3, "=A1+5");
    await setCellInputFromStore(view, 0, 4, "=UNKNOWN()");

    await setSelection(view, 0, 0, 0, 4);
    await submitGoToSpecialKindWithValueTypes(view, "constants", ["text"]);
    await waitForSelection(view, {
      activeCell: { row: 0, col: 1 },
      ranges: [
        { start: { row: 0, col: 1 }, end: { row: 0, col: 1 } },
      ],
    });

    await setSelection(view, 0, 0, 0, 4);
    await submitGoToSpecialKindWithValueTypes(view, "formulas", ["errors"]);
    await waitForSelection(view, {
      activeCell: { row: 0, col: 4 },
      ranges: [
        { start: { row: 0, col: 4 }, end: { row: 0, col: 4 } },
      ],
    });

    await clearSpreadsheetStorage(view);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-go-to-special-value-types-failure");
    throw new Error(
      `Bun WebView Go To Special value type test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("selects visible cells only from Go To Special in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);

    await view.evaluate(`(() => {
      localStorage.setItem('msheet-data', JSON.stringify({
        sheets: {
          sheet_1: {
            id: 'sheet_1',
            name: 'Sheet1',
            cells: {},
            borderEdges: {},
            merges: {},
            columnWidths: {},
            rowHeights: {},
            hiddenColumns: { 2: true },
            hiddenRows: { 1: true },
            filteredRows: { 3: true },
          },
        },
        sheetOrder: ['sheet_1'],
      }));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
      "true",
    );

    await setSelection(view, 0, 0, 4, 3);
    await submitGoToSpecialKind(view, "visibleCellsOnly");
    await waitForSelection(view, {
      activeCell: { row: 0, col: 0 },
      ranges: [
        { start: { row: 0, col: 0 }, end: { row: 0, col: 1 } },
        { start: { row: 0, col: 3 }, end: { row: 0, col: 3 } },
        { start: { row: 2, col: 0 }, end: { row: 2, col: 1 } },
        { start: { row: 2, col: 3 }, end: { row: 2, col: 3 } },
        { start: { row: 4, col: 0 }, end: { row: 4, col: 1 } },
        { start: { row: 4, col: 3 }, end: { row: 4, col: 3 } },
      ],
    });
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-selection-range-index]').length === 0)`,
      "true",
    );
    await clearSpreadsheetStorage(view);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-go-to-visible-cells-only-failure");
    throw new Error(
      `Bun WebView Go To visible cells only test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
