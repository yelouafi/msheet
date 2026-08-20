import { expect, test } from "bun:test";
import { captureFailure, clickCell, ensureWebviewTmpDir, navigateEnglishSpreadsheet, pressKey, rightClickCell, setCellInputFromStore, setSelection, waitForExpression, waitForGridLayoutReady } from "./harness";
import {
  clickByTestId,
  openPageSetupSubmenu,
  setSelectValueByTestId,
  setTextInputByTestId,
} from "./smoke-test-helpers";

test("previews prepared spreadsheet pages and invokes browser printing", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 0, "Quarter");
    await setCellInputFromStore(view, 0, 1, "Summary");
    await setCellInputFromStore(view, 1, 0, "Q1");
    await setCellInputFromStore(view, 1, 1, "1250");
    await setCellInputFromStore(view, 10, 10, "Outside print area");
    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      commands.setSelection({ row: 0, col: 1 }, { row: 0, col: 2 });
      commands.dispatchToolbarMergeCommand({ kind: 'mergeSelection', mode: 'all' });
      commands.dispatchToolbarBorderCommand({ kind: 'applyBorderPreset', preset: 'outer' });
      commands.setSelection({ row: 1, col: 1 }, { row: 1, col: 1 });
      commands.addGreaterThanConditionalFormatRule(1000, {
        bgColor: '#fef3c7',
        textColor: '#92400e',
        bold: true,
      });
    })()`);
    await setSelection(view, 0, 0, 1, 2);
    await openPageSetupSubmenu(view, "print-area");
    await view.click('[data-command-id="set-print-area-from-selection"]');
    await setSelection(view, 0, 0, 0, 0);
    await openPageSetupSubmenu(view, "repeat-titles");
    await view.click('[data-command-id="set-repeat-title-rows"]');
    await openPageSetupSubmenu(view, "repeat-titles");
    await view.click('[data-command-id="set-repeat-title-columns"]');
    await setSelection(view, 1, 1, 1, 1);
    await openPageSetupSubmenu(view, "page-breaks");
    await view.click('[data-command-id="add-row-page-break"]');
    await openPageSetupSubmenu(view, "page-breaks");
    await view.click('[data-command-id="add-column-page-break"]');
    await view.evaluate(`(() => {
      window.print = () => {
        document.documentElement.dataset.printInvoked = 'true';
      };
      document.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'p',
        ctrlKey: true,
        bubbles: true,
        cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="print-preview"]'))`,
      "true",
    );
    await view.evaluate(`(() => {
      window.print = () => {
        document.documentElement.dataset.printInvoked = 'true';
      };
      const button = document.querySelector('[data-testid="print-browser-button"]');
      if (!(button instanceof HTMLButtonElement)) throw new Error('Missing browser print button');
      button.click();
    })()`);
    await waitForExpression(
      view,
      `document.documentElement.dataset.printInvoked ?? ''`,
      "true",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="print-preview-page"]').length)`,
      "4",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="print-area-reference"]')?.textContent?.trim() ?? ''`,
      "A1:C2",
    );
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="print-preview"]')?.textContent?.includes('Outside print area') ?? false)`,
      "false",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="manual-page-break-indicator"]').length)`,
      "4",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="repeat-title-rows-reference"]')?.textContent?.trim() ?? ''`,
      "1",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="repeat-title-columns-reference"]')?.textContent?.trim() ?? ''`,
      "A",
    );
    await waitForExpression(
      view,
      `String(Array.from(document.querySelectorAll('[data-testid="print-preview-page"]')).filter((page) => page.textContent?.includes('Quarter')).length)`,
      "4",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-merged="true"]').length)`,
      "2",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-merged="true"]')?.textContent?.trim() ?? ''`,
      "Summary",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="print-border"]').length > 0)`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const cell = Array.from(document.querySelectorAll('[data-testid="print-preview-page"] div'))
          .find((entry) => entry.textContent?.trim() === '1250');
        return cell instanceof HTMLElement ? getComputedStyle(cell).backgroundColor : '';
      })()`,
      "rgb(254, 243, 199)",
    );
    await view.evaluate(`document.querySelector('[data-testid="header-left-field-kind"]')
      ?.scrollIntoView({ block: 'center' })`);
    await setSelectValueByTestId(view, "header-left-field-kind", "text");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="header-left-custom-text"]'))`,
      "true",
    );
    await setTextInputByTestId(view, "header-left-custom-text", "Quarterly report");
    await Bun.sleep(50);
    await view.evaluate(`document.querySelector('[data-testid="header-left-custom-text"]')?.blur()`);
    await setSelectValueByTestId(view, "footer-center-field-kind", "page-number");
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="print-header-left"]').length)`,
      "4",
    );
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="print-footer-center"]')).map((item) => item.textContent?.trim()).join(',')`,
      "1,2,3,4",
    );
    await clickByTestId(view, "header-footer-clear");
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid^="print-header-"], [data-testid^="print-footer-"]').length)`,
      "0",
    );
    await clickByTestId(view, "repeat-titles-clear");
    await waitForExpression(
      view,
      `String(Array.from(document.querySelectorAll('[data-testid="print-preview-page"]')).filter((page) => page.textContent?.includes('Quarter')).length)`,
      "1",
    );
    await clickByTestId(view, "print-area-clear");
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="print-preview"]')?.textContent?.includes('Outside print area') ?? false)`,
      "true",
    );
    await clickByTestId(view, "manual-page-breaks-clear");
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="manual-page-break-indicator"]').length)`,
      "0",
    );
    await view.evaluate(`(() => {
      const select = document.querySelector('[data-testid="print-orientation"]');
      if (!(select instanceof HTMLSelectElement)) throw new Error('Missing print orientation');
      select.value = 'landscape';
      select.dispatchEvent(new Event('change', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="print-preview-page"]')?.getAttribute('style')?.includes('297mm') ? 'true' : 'false'`,
      "true",
    );
    await view.evaluate(`document.querySelector('[data-testid="print-gridlines"]')
      ?.scrollIntoView({ block: 'center' })`);
    await view.click('[data-testid="print-gridlines"]');
    await view.click('[data-testid="print-headings"]');
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-print-preview-failure");
    throw new Error(
      `Print preview WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 30_000);

test("keeps print preview accessible and usable with frozen panes", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1280,
    height: 800,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      commands.setCellInput(0, 0, 'Frozen header');
      commands.setCellInput(1, 1, 'Printable body');
      commands.setSelection({ row: 1, col: 1 }, { row: 1, col: 1 });
      if (!commands.dispatchToolbarFreezePaneCommand({ kind: 'freezePanesAtActiveCell' })) {
        throw new Error('Expected panes to freeze');
      }
      document.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'p',
        ctrlKey: true,
        bubbles: true,
        cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="print-preview"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Close print preview",
    );
    await waitForExpression(
      view,
      `(() => {
        const preview = document.querySelector('[data-testid="print-preview"]');
        if (!(preview instanceof HTMLElement)) return 'missing';
        const headerCount = Array.from(preview.querySelectorAll('[data-testid="print-cell-text"] span'))
          .filter((entry) => entry.textContent?.trim() === 'Frozen header').length;
        const bodyCount = Array.from(preview.querySelectorAll('[data-testid="print-cell-text"] span'))
          .filter((entry) => entry.textContent?.trim() === 'Printable body').length;
        const rows = preview.querySelector('[data-testid="repeat-title-rows-reference"]')
          ?.textContent?.trim();
        const columns = preview.querySelector('[data-testid="repeat-title-columns-reference"]')
          ?.textContent?.trim();
        return JSON.stringify({ headerCount, bodyCount, rows, columns });
      })()`,
      JSON.stringify({ headerCount: 1, bodyCount: 1, rows: "None", columns: "None" }),
    );
    await view.evaluate(`(() => {
      const dialog = document.querySelector('[data-testid="print-preview"]');
      if (!(dialog instanceof HTMLElement)) throw new Error('Missing print preview');
      const focusable = Array.from(dialog.querySelectorAll([
        'button:not([disabled])',
        'input:not([disabled])',
        'select:not([disabled])',
        'textarea:not([disabled])',
      ].join(',')));
      const last = focusable[focusable.length - 1];
      if (!(last instanceof HTMLElement)) throw new Error('Missing last print control');
      last.focus();
      last.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'Tab',
        bubbles: true,
        cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Close print preview",
    );
    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `String(!document.querySelector('[data-testid="print-preview"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "grid-root",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-print-frozen-focus-failure");
    throw new Error(
      `Frozen-pane print/focus WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("prints table styles and explicit overflow, clip, and wrap text lanes", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const { engine, session } = runtime.getSpreadsheetRuntime();
      const sheetId = session.getState().activeSheetId;
      [
        ['Region', 'Amount'],
        ['North', '1250'],
      ].forEach((row, rowIndex) => row.forEach((value, colIndex) => {
        commands.setCellInput(rowIndex, colIndex, value);
      }));
      commands.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
      if (!session.tables.createFromSelection({ name: 'PrintTable' })) {
        throw new Error('Expected print table creation to succeed');
      }
      engine.setCellInput(sheetId, 3, 0, 'A long value that overflows');
      engine.setCellInput(sheetId, 3, 3, 'Blocker');
      engine.setCellInput(sheetId, 4, 0, 'A long clipped value');
      engine.setCellInput(sheetId, 5, 0, 'A long wrapped value');
      session.selection.setRange({ row: 4, col: 0 }, { row: 4, col: 0 });
      session.toolbar.formatSelectedCells({ wrapStyle: 'clip' });
      session.selection.setRange({ row: 5, col: 0 }, { row: 5, col: 0 });
      session.toolbar.formatSelectedCells({ wrapStyle: 'wrap' });
      document.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'p', ctrlKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="print-preview"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const cell = Array.from(document.querySelectorAll('[data-testid="print-cell"]'))
          .find((entry) => entry.textContent?.trim() === 'Region');
        return cell instanceof HTMLElement
          ? cell.getAttribute('data-structured-style') + ':' + getComputedStyle(cell).backgroundColor
          : '';
      })()`,
      "table:rgb(31, 95, 122)",
    );
    await waitForExpression(
      view,
      `(() => {
        const cell = Array.from(document.querySelectorAll('[data-testid="print-cell"]'))
          .find((entry) => entry.textContent?.trim() === 'A long value that overflows');
        const clip = cell?.querySelector('[data-testid="print-cell-text-clip"]');
        return String(cell instanceof HTMLElement && clip instanceof HTMLElement
          && Number.parseFloat(clip.style.width) > Number.parseFloat(cell.style.width));
      })()`,
      "true",
    );
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="print-cell"]'))
        .filter((entry) => entry.textContent?.trim() === 'A long clipped value')[0]
        ?.getAttribute('data-wrap-style') ?? ''`,
      "clip",
    );
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="print-cell"]'))
        .filter((entry) => entry.textContent?.trim() === 'A long wrapped value')[0]
        ?.getAttribute('data-wrap-style') ?? ''`,
      "wrap",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-print-table-text-layout-failure");
    throw new Error(
      `Table print WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("prints conditional-format data bars and icon sets with hidden values", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      commands.setCellInput(0, 0, '-100');
      commands.setCellInput(0, 1, '200');
      commands.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
      if (!commands.addConditionalFormatRule({
        type: 'dataBar',
        color: '#2563eb',
        negativeColor: '#dc2626',
        axisColor: '#111827',
        showValue: false,
      }, {})) {
        throw new Error('Expected print data-bar rule creation to succeed');
      }
      commands.setCellInput(1, 0, '10');
      commands.setCellInput(1, 1, '90');
      commands.setSelection({ row: 1, col: 0 }, { row: 1, col: 1 });
      if (!commands.addConditionalFormatRule({
        type: 'iconSet',
        iconSet: '3TrafficLights2',
        thresholds: [
          { type: 'number', value: 33 },
          { type: 'number', value: 67 },
        ],
        showValue: false,
      }, {})) {
        throw new Error('Expected print icon-set rule creation to succeed');
      }
      document.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'p', ctrlKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="print-preview"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="print-data-bar"]').length)`,
      "2",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="print-data-bar-axis"]').length)`,
      "2",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="print-icon-set"]').length)`,
      "2",
    );
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="print-icon-set"]'))
        .map((icon) => icon.getAttribute('data-icon-direction')).sort().join(',')`,
      "down,up",
    );
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="print-data-bar"]'))
        .map((bar) => bar.getAttribute('data-direction')).sort().join(',')`,
      "negative,positive",
    );
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="print-data-bar"]'))
        .map((bar) => getComputedStyle(bar).backgroundColor).sort().join(',')`,
      "rgb(220, 38, 38),rgb(37, 99, 235)",
    );
    await waitForExpression(
      view,
      `(() => {
        const cellTexts = Array.from(document.querySelectorAll('[data-testid="print-cell-text"]'))
          .map((entry) => entry.textContent?.trim() ?? '');
        return String(['-100', '200', '10', '90'].every((value) => !cellTexts.includes(value)));
      })()`,
      "true",
    );
    await captureFailure(view, "conditional-format-print-preview");
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-print-data-bar-failure");
    throw new Error(
      `Conditional-format print WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("prints anchored charts and warns visibly for unsupported slicers", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const { engine, session } = runtime.getSpreadsheetRuntime();
      const sheetId = session.getState().activeSheetId;
      [
        ['Month', 'Sales'],
        ['Jan', '100'],
        ['Feb', '200'],
      ].forEach((row, rowIndex) => row.forEach((value, colIndex) => {
        commands.setCellInput(rowIndex, colIndex, value);
      }));
      commands.setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
      const chart = session.sheetObjects.createChartFromSelection({
        cell: { row: 4, col: 0 }, width: 300, height: 180,
      });
      if (!chart) throw new Error('Expected print chart creation to succeed');

      const sourceId = 'webview-print-slicer-source';
      engine.addPivotSource({
        id: sourceId,
        kind: 'range',
        revision: 1,
        refreshPolicy: 'manual',
        sheetId,
        range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
        fieldIds: [sourceId + ':field:1', sourceId + ':field:2'],
      });
      const pivot = engine.createPivotTable({
        sourceId,
        sheetId,
        anchor: { row: 12, col: 0 },
        definition: {
          rowFieldIds: [sourceId + ':field:1'],
          columnFieldIds: [],
          filters: [],
          measures: [{
            id: 'sales-sum',
            sourceFieldId: sourceId + ':field:2',
            caption: 'Sum of Sales',
            summarizeBy: 'sum',
          }],
        },
      });
      if (!pivot.ok) throw new Error('Expected print PivotTable creation to succeed');
      const slicer = engine.createPivotSlicerSheetObject(sheetId, {
        anchor: { cell: { row: 8, col: 3 }, width: 180, height: 120 },
        fieldId: sourceId + ':field:1',
        pivotTableId: pivot.pivotTable.id,
      });
      if (!slicer) throw new Error('Expected print slicer creation to succeed');

      document.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'p', ctrlKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="print-preview"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="print-sheet-object"][data-object-kind="chart"] [data-chart-kind="column"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="print-sheet-object"] [data-testid^="chart-bar-"]').length > 0)`,
      "true",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="print-unsupported-object"]').length)`,
      "1",
    );
    await waitForExpression(
      view,
      `String(Array.from(document.querySelectorAll('[data-testid="print-warning"]'))
        .some((warning) => warning.getAttribute('data-warning-kind') === 'unsupported-sheet-object'))`,
      "true",
    );
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="print-warnings"]')?.textContent?.includes('cannot be printed yet') ?? false)`,
      "true",
    );
    await captureFailure(view, "floating-object-print-preview");
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-print-floating-object-failure");
    throw new Error(
      `Floating-object print WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("prints generated PivotTable results with their semantic palette", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const { session } = runtime.getSpreadsheetRuntime();
      [
        ['Region', 'Units', 'Sales'],
        ['East', '2', '20'],
        ['West', '3', '30'],
      ].forEach((row, rowIndex) => row.forEach((value, colIndex) => {
        commands.setCellInput(rowIndex, colIndex, value);
      }));
      commands.setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      const created = session.pivotTables.dispatchCreateCommand({
        kind: 'createPivotTableFromSelection',
        destination: { kind: 'newSheet' },
        initialFieldPlacement: 'automatic',
      });
      if (!created.ok) throw new Error('Expected PivotTable creation to succeed');
      document.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'p', ctrlKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="print-preview"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-structured-style="pivot-table"]').length > 0)`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const cell = Array.from(document.querySelectorAll('[data-testid="print-cell"]'))
          .find((entry) => entry.textContent?.trim() === 'Sum of Units');
        return cell instanceof HTMLElement
          ? getComputedStyle(cell).backgroundColor
          : '';
      })()`,
      "rgb(217, 234, 211)",
    );
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="print-preview"]')?.textContent?.includes('East') ?? false)`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-print-pivot-table-failure");
    throw new Error(
      `PivotTable print WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("downloads, edits, and safely reopens portable native workbooks", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 0, "Portable original");
    await setCellInputFromStore(view, 0, 1, "=1+2");
    await view.evaluate(`(() => {
      globalThis.__nativeDownloads = [];
      URL.createObjectURL = (blob) => {
        const index = globalThis.__nativeDownloads.length;
        globalThis.__nativeDownloads.push({ blob, download: '', href: 'blob:native-' + index });
        return 'blob:native-' + index;
      };
      URL.revokeObjectURL = () => {};
      HTMLAnchorElement.prototype.click = function () {
        const entry = globalThis.__nativeDownloads.at(-1);
        if (entry) {
          entry.download = this.download;
          entry.href = this.href;
        }
      };
      document.dispatchEvent(new KeyboardEvent('keydown', {
        key: 's',
        ctrlKey: true,
        shiftKey: true,
        bubbles: true,
        cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `String(globalThis.__nativeDownloads?.length ?? 0)`,
      "1",
    );
    await waitForExpression(
      view,
      `(async () => {
        const entry = globalThis.__nativeDownloads?.[0];
        if (!entry) return '';
        const envelope = JSON.parse(await entry.blob.text());
        const sheetId = envelope.document.sheetOrder[0];
        return JSON.stringify({
          download: entry.download,
          format: envelope.format,
          formula: envelope.document.sheets[sheetId].cells['0,1'].input,
          value: envelope.document.sheets[sheetId].cells['0,0'].input,
          version: envelope.version,
        });
      })()`,
      JSON.stringify({
        download: "Untitled spreadsheet.msheet",
        format: "msheet",
        formula: "=1+2",
        value: "Portable original",
        version: 1,
      }),
    );

    await view.evaluate(`document.dispatchEvent(new KeyboardEvent('keydown', {
      key: 'n', ctrlKey: true, bubbles: true, cancelable: true,
    }))`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const sheetId = engine.getState().sheetOrder[0];
        return JSON.stringify({
          input: engine.getCellData(sheetId, 0, 0)?.input ?? null,
          name: document.querySelector('[data-testid="workbook-name"]')?.textContent ?? '',
        });
      })()`,
      JSON.stringify({ input: null, name: "Untitled spreadsheet" }),
    );

    await view.evaluate(`(async () => {
      const display = await import('/src/store/display-language-model.ts');
      display.setDisplayLanguage('fr');
      const input = document.querySelector('[data-testid="native-workbook-file-input"]');
      const entry = globalThis.__nativeDownloads?.[0];
      if (!(input instanceof HTMLInputElement) || !entry) throw new Error('Missing native input');
      const file = new File([await entry.blob.text()], 'Quarterly.msheet', {
        type: 'application/vnd.msheet+json',
      });
      Object.defineProperty(input, 'files', { configurable: true, value: [file] });
      input.dispatchEvent(new Event('change', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const display = await import('/src/store/display-language-model.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const sheetId = engine.getState().sheetOrder[0];
        return JSON.stringify({
          displayLanguage: display.getDisplayLanguage(),
          input: engine.getCellData(sheetId, 0, 0)?.input ?? null,
          name: document.querySelector('[data-testid="workbook-name"]')?.textContent ?? '',
        });
      })()`,
      JSON.stringify({
        displayLanguage: "fr",
        input: "Portable original",
        name: "Quarterly",
      }),
    );

    await setCellInputFromStore(view, 0, 0, "Portable edited");
    await view.evaluate(`document.dispatchEvent(new KeyboardEvent('keydown', {
      key: 's', ctrlKey: true, shiftKey: true, bubbles: true, cancelable: true,
    }))`);
    await waitForExpression(
      view,
      `String(globalThis.__nativeDownloads?.length ?? 0)`,
      "2",
    );
    await view.evaluate(`document.dispatchEvent(new KeyboardEvent('keydown', {
      key: 'n', ctrlKey: true, bubbles: true, cancelable: true,
    }))`);
    await view.evaluate(`(async () => {
      const input = document.querySelector('[data-testid="native-workbook-file-input"]');
      const entry = globalThis.__nativeDownloads?.[1];
      if (!(input instanceof HTMLInputElement) || !entry) throw new Error('Missing second download');
      const file = new File([await entry.blob.text()], 'Roundtrip.msheet', {
        type: 'application/vnd.msheet+json',
      });
      Object.defineProperty(input, 'files', { configurable: true, value: [file] });
      input.dispatchEvent(new Event('change', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const sheetId = engine.getState().sheetOrder[0];
        return JSON.stringify({
          download: globalThis.__nativeDownloads?.[1]?.download ?? '',
          input: engine.getCellData(sheetId, 0, 0)?.input ?? null,
          name: document.querySelector('[data-testid="workbook-name"]')?.textContent ?? '',
        });
      })()`,
      JSON.stringify({
        download: "Quarterly.msheet",
        input: "Portable edited",
        name: "Roundtrip",
      }),
    );

    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      globalThis.__runtimeBeforeMalformed = runtime.getSpreadsheetRuntime().id;
      const input = document.querySelector('[data-testid="native-workbook-file-input"]');
      if (!(input instanceof HTMLInputElement)) throw new Error('Missing native input');
      const file = new File(['{'], 'broken.msheet', { type: 'application/vnd.msheet+json' });
      Object.defineProperty(input, 'files', { configurable: true, value: [file] });
      input.dispatchEvent(new Event('change', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const display = await import('/src/store/display-language-model.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const sheetId = engine.getState().sheetOrder[0];
        const recovery = JSON.parse(localStorage.getItem('msheet-data') ?? 'null');
        return JSON.stringify({
          displayLanguage: display.getDisplayLanguage(),
          input: engine.getCellData(sheetId, 0, 0)?.input ?? null,
          recoveryInput: recovery?.sheets?.[recovery.sheetOrder?.[0]]?.cells?.['0,0']?.input ?? null,
          runtimeUnchanged: runtime.getSpreadsheetRuntime().id === globalThis.__runtimeBeforeMalformed,
          hasError: !!document.querySelector('[role="alert"]'),
        });
      })()`,
      JSON.stringify({
        displayLanguage: "fr",
        input: "Portable edited",
        recoveryInput: "Portable edited",
        runtimeUnchanged: true,
        hasError: true,
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-native-workbook-failure");
    throw new Error(
      `Native workbook WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 25_000);

test("authors and safely activates hyperlinks in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1280,
    height: 800,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await clickCell(view, 0, 0);
    await view.evaluate(`document.dispatchEvent(new KeyboardEvent('keydown', {
      key: 'k', code: 'KeyK', ctrlKey: true, bubbles: true, cancelable: true,
    }))`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="hyperlink-dialog"]'))`,
      "true",
    );
    await setTextInputByTestId(view, "hyperlink-display-text", "Documentation");
    await setTextInputByTestId(view, "hyperlink-target", "example.com/guide");
    await setTextInputByTestId(view, "hyperlink-tooltip", "Open the guide");
    await view.click('[data-testid="hyperlink-save"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const { engine, session } = runtime.getSpreadsheetRuntime();
        const cell = engine.getCellData(session.getState().activeSheetId, 0, 0);
        return JSON.stringify({ input: cell?.input, hyperlink: cell?.hyperlink });
      })()`,
      JSON.stringify({
        input: "Documentation",
        hyperlink: {
          kind: "external",
          target: "https://example.com/guide",
          display: "Documentation",
          tooltip: "Open the guide",
        },
      }),
    );

    await view.evaluate(`(() => {
      window.__msheetOpenedLinks = [];
      window.open = (url, target, features) => {
        window.__msheetOpenedLinks.push({ url: String(url), target, features });
        return null;
      };
    })()`);
    await clickCell(view, 0, 0);
    await waitForExpression(view, `JSON.stringify(window.__msheetOpenedLinks)`, "[]");
    await rightClickCell(view, 0, 0);
    await view.click('[data-testid="grid-context-menu-activate-hyperlink"]');
    const openedLinks = JSON.stringify([{
      url: "https://example.com/guide",
      target: "_blank",
      features: "noopener,noreferrer",
    }]);
    await waitForExpression(
      view,
      `JSON.stringify(window.__msheetOpenedLinks)`,
      openedLinks,
    );

    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const { engine, session } = runtime.getSpreadsheetRuntime();
      engine.setCellHyperlink(session.getState().activeSheetId, 0, 0, {
        kind: 'external', target: 'javascript:alert(1)',
      });
    })()`);
    await rightClickCell(view, 0, 0);
    await view.click('[data-testid="grid-context-menu-activate-hyperlink"]');
    await waitForExpression(
      view,
      `String(Array.from(document.querySelectorAll('[role="alert"]'))
        .some((element) => element.textContent?.includes('blocked')))`,
      "true",
    );
    expect(String(await view.evaluate(`JSON.stringify(window.__msheetOpenedLinks)`)))
      .toBe(openedLinks);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-hyperlink-failure");
    throw new Error(
      `Bun WebView hyperlink test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 25_000);

test("manages and navigates a worksheet-scoped named range in a real browser", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await clickByTestId(view, "add-sheet-button");
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="sheet-tab"]').length)`,
      "2",
    );
    await view.evaluate(`(() => {
      const firstSheet = document.querySelectorAll('[data-testid="sheet-tab"]')[0];
      if (!(firstSheet instanceof HTMLButtonElement)) throw new Error('Missing first sheet tab');
      firstSheet.click();
    })()`);
    await setSelection(view, 1, 1, 2, 2);
    await view.evaluate(`(() => {
      const data = Array.from(document.querySelectorAll('[role="menubar"] [role="menuitem"]'))
        .find((entry) => entry.textContent?.trim() === 'Data');
      if (!(data instanceof HTMLButtonElement)) throw new Error('Missing Data menu');
      data.click();
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-command-id="named-range-manager"]'))`,
      "true",
    );
    await view.click('[data-command-id="named-range-manager"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="named-range-manager-layer"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="named-range-reference"]')?.value ?? ''`,
      "='Sheet1'!$B$2:$C$3",
    );
    await clickByTestId(view, "named-range-reference-pick");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="named-range-reference"]')?.getAttribute('data-picking') ?? ''`,
      "true",
    );
    await view.evaluate(`(() => {
      const secondSheet = document.querySelectorAll('[data-testid="sheet-tab"]')[1];
      if (!(secondSheet instanceof HTMLButtonElement)) throw new Error('Missing second sheet tab');
      secondSheet.click();
    })()`);
    await setSelection(view, 3, 3, 4, 4);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="named-range-reference"]')?.value ?? ''`,
      "='Sheet2'!$D$4:$E$5",
    );
    await view.evaluate(`document.body.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }))`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="named-range-reference"]')?.getAttribute('data-picking') ?? ''`,
      "true",
    );
    await clickByTestId(view, "named-range-reference-done");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const state = runtime.getSpreadsheetRuntime().session.getState();
        return JSON.stringify({
          activeCell: state.selection.activeCell,
          picking: document.querySelector('[data-testid="named-range-reference"]')
            ?.getAttribute('data-picking') ?? '',
          reference: document.querySelector('[data-testid="named-range-reference"]')?.value ?? '',
        });
      })()`,
      JSON.stringify({
        activeCell: { row: 1, col: 1 },
        picking: "false",
        reference: "='Sheet2'!$D$4:$E$5",
      }),
    );

    const sheetId = String(await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      return runtime.getSpreadsheetRuntime().session.getState().activeSheetId;
    })()`));
    await setTextInputByTestId(view, "named-range-name", "BrowserBlock");
    await setSelectValueByTestId(view, "named-range-scope", `worksheet:${sheetId}`);
    await clickByTestId(view, "named-range-save");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const item = runtime.getSpreadsheetRuntime().session.namedRanges
          .getReadModel().items.find((entry) => entry.name === 'BrowserBlock');
        return JSON.stringify(item ? {
          reference: item.reference,
          scope: item.scope,
        } : null);
      })()`,
      JSON.stringify({
        reference: "='Sheet2'!$D$4:$E$5",
        scope: { kind: "worksheet", sheetId },
      }),
    );

    await setTextInputByTestId(view, "named-range-reference", "='Sheet1'!$F$6:$G$7");
    await clickByTestId(view, "named-range-save");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        return runtime.getSpreadsheetRuntime().session.namedRanges
          .getReadModel().items[0]?.reference ?? '';
      })()`,
      "='Sheet1'!$F$6:$G$7",
    );
    await clickByTestId(view, "named-range-navigate");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const state = runtime.getSpreadsheetRuntime().session.getState();
        return JSON.stringify({
          activeCell: state.selection.activeCell,
          dialogOpen: !!document.querySelector('[data-testid="named-range-manager-layer"]'),
          range: state.selection.ranges[0],
        });
      })()`,
      JSON.stringify({
        activeCell: { row: 5, col: 5 },
        dialogOpen: false,
        range: { start: { row: 5, col: 5 }, end: { row: 6, col: 6 } },
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-named-range-manager-failure");
    throw new Error(
      `Bun WebView named-range manager test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("downloads and safely reopens the XLSX workbook-semantics baseline", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 0, "Label");
    await setCellInputFromStore(view, 0, 1, "Value");
    await setCellInputFromStore(view, 1, 0, "Browser XLSX");
    await setCellInputFromStore(view, 1, 1, "=1+2");
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const sheetId = engine.getState().sheetOrder[0];
      engine.setSheetTabColor(sheetId, '#7c3aed');
      engine.defineNamedRange('BrowserData', {
        sheetId,
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
      });
      const table = engine.createTableFromRange(sheetId, {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 1, col: 1 },
      }, { name: 'BrowserTable' });
      if (!table) throw new Error('Expected BrowserTable creation');
      const filterTarget = { kind: 'table', sheetId, tableId: table.id };
      engine.setFilterTargetColumnCriterion(
        filterTarget,
        0,
        { type: 'equals', value: 'Browser XLSX' },
      );
      engine.sortFilterTargetByColumn(filterTarget, 1, 'desc');
      engine.groupRows(sheetId, 2, 2);
      engine.groupColumns(sheetId, 2, 2);
      const rowGroup = engine.getOutlineGroups(sheetId, 'row')[0];
      if (!rowGroup) throw new Error('Expected row outline group');
      engine.setOutlineGroupCollapsed(sheetId, 'row', rowGroup.id, true);
      engine.addConditionalFormatRule(sheetId, {
        ranges: [{ start: { row: 1, col: 1 }, end: { row: 1, col: 1 } }],
        condition: { type: 'cellValue', operator: 'greaterThan', value: 2 },
        format: { bgColor: '#dcfce7' },
      });
      engine.addConditionalFormatRule(sheetId, {
        ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
        condition: { type: 'text', operator: 'equalTo', value: 'Browser XLSX' },
        format: { bold: true },
      });
      engine.addConditionalFormatRule(sheetId, {
        ranges: [{ start: { row: 1, col: 1 }, end: { row: 1, col: 1 } }],
        condition: {
          type: 'dataBar',
          color: '#2563eb',
          negativeColor: '#dc2626',
          axisColor: '#111827',
          showValue: false,
        },
        format: {},
      });
      engine.setWorksheetPrintSettings(sheetId, {
        orientation: 'landscape',
        scaling: { kind: 'fit-width' },
        printGridlines: true,
        printArea: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }],
      });
      engine.formatCells(sheetId, [{ row: 1, col: 0 }], { wrapStyle: 'clip' });
    })()`);
    await view.evaluate(`(() => {
      globalThis.__xlsxDownloads = [];
      URL.createObjectURL = (blob) => {
        const index = globalThis.__xlsxDownloads.length;
        globalThis.__xlsxDownloads.push({ blob, download: '', href: 'blob:xlsx-' + index });
        return 'blob:xlsx-' + index;
      };
      URL.revokeObjectURL = () => {};
      HTMLAnchorElement.prototype.click = function () {
        const entry = globalThis.__xlsxDownloads.at(-1);
        if (entry) {
          entry.download = this.download;
          entry.href = this.href;
        }
      };
      document.querySelector('[role="menuitem"][aria-controls="app-menu-file"]')?.click();
    })()`);
    await view.click('[data-testid="app-menu-submenu-file-download"]');
    await waitForExpression(
      view,
      `String(document.querySelector('[data-menu-category="file"] [data-command-id="file-download-xlsx"]') instanceof HTMLButtonElement)`,
      "true",
    );
    await view.click('[data-menu-category="file"] [data-command-id="file-download-xlsx"]');
    await waitForExpression(
      view,
      `String(globalThis.__xlsxDownloads?.length ?? 0)`,
      "1",
      10_000,
    );
    await waitForExpression(
      view,
      `(async () => {
        const entry = globalThis.__xlsxDownloads?.[0];
        if (!entry) return '';
        const bytes = new Uint8Array(await entry.blob.arrayBuffer());
        return JSON.stringify({
          download: entry.download,
          mimeType: entry.blob.type,
          zip: String.fromCharCode(bytes[0] ?? 0, bytes[1] ?? 0),
        });
      })()`,
      JSON.stringify({
        download: "Untitled spreadsheet.xlsx",
        mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        zip: "PK",
      }),
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="xlsx-warning-details"] summary')?.textContent?.trim() ?? ''`,
      "Compatibility details (1)",
    );
    await view.click('[data-testid="xlsx-warning-details"] summary');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="xlsx-warning-details"] li')?.textContent?.trim() ?? ''`,
      "Sheet1: Clip text behavior is exported as ordinary unwrapped text.",
    );
    await captureFailure(view, "webview-xlsx-warning-details");

    await view.evaluate(`document.dispatchEvent(new KeyboardEvent('keydown', {
      key: 'n', ctrlKey: true, bubbles: true, cancelable: true,
    }))`);
    await view.evaluate(`(async () => {
      const input = document.querySelector('[data-testid="native-workbook-file-input"]');
      const entry = globalThis.__xlsxDownloads?.[0];
      if (!(input instanceof HTMLInputElement) || !entry) throw new Error('Missing XLSX input');
      const file = new File([entry.blob], 'Browser roundtrip.xlsx', {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      Object.defineProperty(input, 'files', { configurable: true, value: [file] });
      input.dispatchEvent(new Event('change', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const sheetId = engine.getState().sheetOrder[0];
        const state = engine.getState();
        const dataBar = state.sheets[sheetId]?.conditionalFormats
          ?.find((rule) => rule.condition.type === 'dataBar')?.condition ?? null;
        return JSON.stringify({
          conditionalFormats: state.sheets[sheetId]?.conditionalFormats?.length ?? 0,
          dataBar,
          formula: engine.getCellData(sheetId, 1, 1)?.input ?? null,
          input: engine.getCellData(sheetId, 1, 0)?.input ?? null,
          name: document.querySelector('[data-testid="workbook-name"]')?.textContent ?? '',
          namedRange: state.namedRanges?.BROWSERDATA?.name ?? null,
          orientation: state.sheets[sheetId]?.printSettings?.orientation ?? null,
          rowGroup: state.sheets[sheetId]?.rowGroups?.[0]
              ? {
                start: state.sheets[sheetId].rowGroups[0].start,
                end: state.sheets[sheetId].rowGroups[0].end,
                collapsed: state.sheets[sheetId].rowGroups[0].collapsed,
              }
            : null,
          tabColor: state.sheets[sheetId]?.tabColor ?? null,
          table: Object.values(state.tables ?? {})[0]?.name ?? null,
          tableFilter: Object.values(state.tables ?? {})[0]?.filter ?? null,
        });
      })()`,
      JSON.stringify({
        conditionalFormats: 3,
        dataBar: {
          type: "dataBar",
          color: "#2563eb",
          negativeColor: "#dc2626",
          axisColor: "#111827",
          showValue: false,
        },
        formula: "=1+2",
        input: "Browser XLSX",
        name: "Browser roundtrip",
        namedRange: "BrowserData",
        orientation: "landscape",
        rowGroup: { start: 2, end: 3, collapsed: true },
        tabColor: "#7c3aed",
        table: "BrowserTable",
        tableFilter: {
          criteria: { 0: { type: "equals", value: "Browser XLSX" } },
          sort: { kind: "value", col: 1, order: "desc" },
        },
      }),
      10_000,
    );

    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      globalThis.__runtimeBeforeBrokenXlsx = runtime.getSpreadsheetRuntime().id;
      const input = document.querySelector('[data-testid="native-workbook-file-input"]');
      if (!(input instanceof HTMLInputElement)) throw new Error('Missing XLSX input');
      const file = new File(['broken'], 'broken.xlsx', {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      Object.defineProperty(input, 'files', { configurable: true, value: [file] });
      input.dispatchEvent(new Event('change', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const sheetId = engine.getState().sheetOrder[0];
        return JSON.stringify({
          input: engine.getCellData(sheetId, 1, 0)?.input ?? null,
          runtimeUnchanged: runtime.getSpreadsheetRuntime().id === globalThis.__runtimeBeforeBrokenXlsx,
          hasError: !!document.querySelector('[role="alert"]'),
        });
      })()`,
      JSON.stringify({
        input: "Browser XLSX",
        runtimeUnchanged: true,
        hasError: true,
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-xlsx-workbook-failure");
    throw new Error(
      `XLSX workbook WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);
