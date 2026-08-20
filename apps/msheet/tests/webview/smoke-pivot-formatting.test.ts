import { test } from "bun:test";
import { captureFailure, clickCell, ensureWebviewTmpDir, navigateEnglishSpreadsheet, pressKey, rightClickCell, setCellInputFromStore, setSelection, waitForExpression, waitForGridKeyboardClipboardReady, waitForGridLayoutReady } from "./harness";
import {
  clickButtonByLabel,
  clickButtonByText,
  clickCheckboxByTestId,
  pointerDragPivotField,
  populateActivePivotWithAutomaticFields,
  setSelectValueByTestId,
  setTextInputByTestId,
} from "./smoke-test-helpers";

test("authors and evaluates conditional-format icon sets in a real browser", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 0, "0");
    await setCellInputFromStore(view, 1, 0, "50");
    await setCellInputFromStore(view, 2, 0, "100");
    await setCellInputFromStore(view, 0, 1, "67");
    await setSelection(view, 0, 0, 2, 0);
    await clickButtonByLabel(view, "Conditional formatting");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="complementary"][aria-label="Conditional formatting"]'))`,
      "true",
    );
    await clickButtonByText(view, "New rule");
    await view.click('[data-testid="conditional-format-rule-family-select"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="conditional-format-rule-family-menu"]'))`,
      "true",
    );
    await view.evaluate(`(() => {
      const button = Array.from(document.querySelectorAll(
        '[data-testid="conditional-format-rule-family-menu"] button',
      )).find((entry) => entry.textContent?.trim() === 'Visual');
      if (!(button instanceof HTMLButtonElement)) throw new Error('Missing Visual rule family');
      button.click();
    })()`);
    await view.click('[data-testid="conditional-format-rule-option-select"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="conditional-format-rule-option-menu"]'))`,
      "true",
    );
    await view.evaluate(`(() => {
      const button = Array.from(document.querySelectorAll(
        '[data-testid="conditional-format-rule-option-menu"] button',
      )).find((entry) => entry.textContent?.trim() === 'Icon set');
      if (!(button instanceof HTMLButtonElement)) throw new Error('Missing Icon set rule');
      button.click();
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="conditional-format-icon-set-select"]'))`,
      "true",
    );
    await view.evaluate(`document.querySelector('[data-testid="conditional-format-icon-set-select"]')?.focus()`);
    await pressKey(view, "ArrowDown");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="conditional-format-icon-set-menu"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "conditional-format-icon-set-option-3Arrows",
    );
    await captureFailure(view, "conditional-format-icon-set-picker");
    await pressKey(view, "ArrowDown");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "conditional-format-icon-set-option-3ArrowsGray",
    );
    await pressKey(view, "End");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "conditional-format-icon-set-option-3TrafficLights2",
    );
    await pressKey(view, "Home");
    await pressKey(view, "t");
    await pressKey(view, "r");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "conditional-format-icon-set-option-3TrafficLights1",
    );
    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="conditional-format-icon-set-menu"]'))`,
      "false",
    );
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "conditional-format-icon-set-select",
    );
    await pressKey(view, "ArrowDown");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "conditional-format-icon-set-option-3Arrows",
    );
    await pressKey(view, "Enter");
    await view.evaluate(`(() => {
      const reverse = document.querySelector('[data-testid="conditional-format-icon-set-reverse"]');
      const showIconOnly = document.querySelector('[data-testid="conditional-format-icon-set-show-icon-only"]');
      if (!(reverse instanceof HTMLInputElement) || !(showIconOnly instanceof HTMLInputElement)) {
        throw new Error('Missing icon-set options');
      }
      reverse.click();
      showIconOnly.click();
    })()`);
    await view.click('[data-testid="conditional-format-max-stop-reference"]');
    await clickCell(view, 0, 1);
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="conditional-format-max-stop-value"]');
        const type = document.querySelector('select[aria-label="High threshold type"]');
        return JSON.stringify({
          value: input instanceof HTMLInputElement ? input.value : null,
          type: type instanceof HTMLSelectElement ? type.value : null,
        });
      })()`,
      JSON.stringify({ value: "=B1", type: "percent" }),
    );
    await captureFailure(view, "conditional-format-icon-set-editor");
    await clickButtonByText(view, "Add rule");

    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const session = binding.getSpreadsheetSessionRuntimeBinding().session;
        const low = session.grid.getCellReadModel(0, 0).cell?.format?.iconSet ?? null;
        const high = session.grid.getCellReadModel(2, 0).cell?.format?.iconSet ?? null;
        return JSON.stringify({ low, high });
      })()`,
      JSON.stringify({
        low: { iconSet: "3Arrows", iconIndex: 2, showValue: false },
        high: { iconSet: "3Arrows", iconIndex: 0, showValue: false },
      }),
    );
    await captureFailure(view, "conditional-format-icon-set");
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-conditional-format-icon-set-failure");
    throw new Error(
      `Conditional-format icon-set WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 25_000);

test("shows PivotTable source details from the grid menu in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "Sales"],
      ["East", "10"],
      ["West", "20"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 2, 1);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );

    await setSelection(view, 3, 1, 3, 1);
    await rightClickCell(view, 3, 1);
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[data-testid="grid-context-menu-show-pivot-details"]',
      ))`,
      "true",
    );
    await view.click('[data-testid="grid-context-menu-show-pivot-details"]');

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const engine = runtime.getSpreadsheetRuntime().engine;
        const activeSheetId = binding.getSpreadsheetSessionRuntimeBinding()
          .session.getState().activeSheetId;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        const cell = (row, col) => plain(
          engine.getCellData(activeSheetId, row, col)?.value ?? null,
        );
        return JSON.stringify({
          onNewSheet: activeSheetId !== pivotTable?.sheetId,
          sheetCount: engine.getState().sheetOrder.length,
          headers: [cell(0, 0), cell(0, 1)],
          firstRecord: [cell(1, 0), cell(1, 1)],
          secondRecord: [cell(2, 0), cell(2, 1)],
          headerBold: engine.getCellData(activeSheetId, 0, 0)?.format?.bold
            ?? false,
        });
      })()`,
      JSON.stringify({
        onNewSheet: true,
        sheetCount: 3,
        headers: ["Region", "Sales"],
        firstRecord: ["East", 10],
        secondRecord: ["West", 20],
        headerBold: true,
      }),
    );
    await captureFailure(view, "pivot-show-details");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-show-details-failure",
    );
    throw new Error(
      `Bun WebView PivotTable Show Details test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("shows filtered-out PivotTable items as blank rows in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "Channel", "Sales"],
      ["East", "Online", "10"],
      ["West", "Retail", "20"],
      ["North", "Online", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, rows.length - 1, rows[0]!.length - 1);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );

    await view.evaluate(`(async () => {
      const binding = await import(
        '/src/store/spreadsheet-session-runtime-binding.ts'
      );
      const session = binding.getSpreadsheetSessionRuntimeBinding().session;
      const model = session.pivotTables.getFieldListReadModel();
      const channel = model?.areas.rows.find(
        (item) => item.fieldId === 'pivot-source-1:field:2',
      );
      if (!channel) throw new Error('Missing Channel row field');
      const moved = session.pivotTables.dispatchFieldCommand({
        kind: 'movePivotTableField',
        pivotTableId: model.pivotTableId,
        itemId: channel.id,
        fromArea: 'rows',
        toArea: 'filters',
      });
      if (!moved.ok) throw new Error('Could not move Channel to Filters');
      const nextModel = session.pivotTables.getFieldListReadModel();
      const channelFilter = nextModel?.areas.filters[0]?.filter;
      const online = channelFilter?.members.find(
        (member) => member.label === 'Online',
      );
      if (!channelFilter || !online) {
        throw new Error('Missing Online Channel filter item');
      }
      const filtered = session.pivotTables.dispatchFieldCommand({
        ...channelFilter.applyCommand,
        selectedMemberKeys: [online.key],
      });
      if (!filtered.ok) throw new Error('Could not filter Channel to Online');
    })()`);
    await view.click(
      '[data-testid="pivot-configure-pivot-source-1:field:1"]',
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[data-testid="pivot-show-items-with-no-data-pivot-source-1:field:1"]',
      ))`,
      "true",
    );

    await clickCheckboxByTestId(
      view,
      "pivot-show-items-with-no-data-pivot-source-1:field:1",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : null;
        const plain = (value) => (
          value && typeof value === 'object' && 'value' in value
            ? Number(value.value)
            : value ?? null
        );
        const westCell = state?.result?.cells.find((cell) => (
          cell.role === 'value'
          && cell.coordinates.row.at(-1)?.value === 'West'
        ));
        const checkbox = document.querySelector(
          '[data-testid="pivot-show-items-with-no-data-pivot-source-1:field:1"]',
        );
        return JSON.stringify({
          checked: checkbox instanceof HTMLInputElement
            ? checkbox.checked
            : false,
          showItemsWithNoDataFieldIds:
            pivotTable?.definition.showItemsWithNoDataFieldIds ?? [],
          end: state?.region.range.end ?? null,
          rows: pivotTable ? [1, 2, 3, 4].map((row) => ({
            label: plain(engine.getCellData(pivotTable.sheetId, row, 0)?.value),
            value: plain(engine.getCellData(pivotTable.sheetId, row, 1)?.value),
          })) : [],
          west: westCell ? {
            value: plain(westCell.value),
            sourceRecordCount: westCell.sourceRecordCount,
            coordinates: westCell.coordinates.row.map(
              (member) => member.value,
            ),
          } : null,
        });
      })()`,
      JSON.stringify({
        checked: true,
        showItemsWithNoDataFieldIds: ["pivot-source-1:field:1"],
        end: { row: 4, col: 1 },
        rows: [
          { label: "East", value: 10 },
          { label: "West", value: null },
          { label: "North", value: 30 },
          { label: "Grand Total", value: 40 },
        ],
        west: {
          value: null,
          sourceRecordCount: 0,
          coordinates: ["West"],
        },
      }),
    );
    await captureFailure(view, "pivot-show-items-with-no-data");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-show-items-with-no-data-failure",
    );
    throw new Error(
      `Bun WebView PivotTable show-items-with-no-data test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("formats a PivotTable measure through Value Field Settings in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "Units", "Sales"],
      ["East", "2", "20"],
      ["West", "3", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 2, 2);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );

    await clickButtonByLabel(
      view,
      "Value Field Settings for Sum of Sales",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-value-field-settings-dialog"]'))`,
      "true",
    );
    await view.click(
      '[data-testid="pivot-table-measure-display-format-button"]',
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="menu"][aria-label="Number format options"]'))`,
      "true",
    );
    await captureFailure(view, "pivot-measure-number-format-picker");

    await view.evaluate(`(() => {
      const menu = document.querySelector(
        '[role="menu"][aria-label="Number format options"]',
      );
      const button = Array.from(menu?.querySelectorAll("button") ?? []).find(
        (candidate) => candidate.querySelector(
          "span.min-w-0",
        )?.textContent?.trim() === "Currency",
      );
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error("Missing Currency number-format option");
      }
      button.click();
    })()`);
    await view.click('[data-testid="pivot-table-measure-caption-submit"]');

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const measure = pivotTable?.definition.measures.find(
          (candidate) => candidate.sourceFieldId === "pivot-source-1:field:3",
        );
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : null;
        const valueCells = state?.layout?.cells.filter(
          (cell) => cell.measureId === measure?.id
            && (
              cell.role === "value"
              || cell.role === "columnGrandTotal"
              || cell.role === "rowGrandTotal"
              || cell.role === "grandTotal"
              || cell.role === "subtotal"
            ),
        ) ?? [];
        const formats = pivotTable
          ? valueCells.map((cell) => engine.getCellData(
              pivotTable.sheetId,
              pivotTable.anchor.row + cell.offset.row,
              pivotTable.anchor.col + cell.offset.col,
            )?.format?.displayFormat ?? null)
          : [];
        return JSON.stringify({
          dialogOpen: !!document.querySelector(
            '[data-testid="pivot-table-value-field-settings-dialog"]',
          ),
          displayFormat: measure?.displayFormat ?? null,
          formattedValueCells: formats.length,
          everyValueCellFormatted:
            formats.length > 0 && formats.every(
              (format) => format === measure?.displayFormat,
            ),
        });
      })()`,
      JSON.stringify({
        dialogOpen: false,
        displayFormat: "$#,##0.00",
        formattedValueCells: 3,
        everyValueCellFormatted: true,
      }),
    );
    await captureFailure(view, "pivot-measure-number-format-applied");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-measure-number-format-failure",
    );
    throw new Error(
      `Bun WebView PivotTable measure number-format test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("applies PivotTable style presets and banding in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 960,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "Quarter", "Units", "Sales"],
      ["East", "Q1", "2", "20"],
      ["East", "Q2", "4", "40"],
      ["North", "Q1", "3", "30"],
      ["South", "Q1", "5", "50"],
      ["West", "Q2", "6", "60"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, rows.length - 1, rows[0]!.length - 1);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-style"]'))`,
      "true",
    );

    await view.click('[data-testid="pivot-layout-style-toggle"]');
    await view.click('[data-testid="pivot-style-preset-mediumGreen"]');
    await view.click('[data-testid="pivot-style-option-bandedColumns"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const engine = runtime.getSpreadsheetRuntime().engine;
        const session = binding.getSpreadsheetSessionRuntimeBinding().session;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const headerStyle = session.grid.getCellReadModel(0, 2)
          .pivotTableStyle;
        const bodyStyle = session.grid.getCellReadModel(1, 2)
          .pivotTableStyle;
        return JSON.stringify({
          style: pivotTable?.definition.style ?? null,
          headerStyle: headerStyle
            ? {
                styleId: headerStyle.styleId,
                role: headerStyle.role,
                bodyRowIndex: headerStyle.bodyRowIndex,
              }
            : null,
          bodyStyle: bodyStyle
            ? {
                role: bodyStyle.role,
                bodyRowIndex: bodyStyle.bodyRowIndex,
                dataColumnIndex: bodyStyle.dataColumnIndex,
                bandedRows: bodyStyle.bandedRows,
                bandedColumns: bodyStyle.bandedColumns,
              }
            : null,
          mediumSelected: document.querySelector(
            '[data-testid="pivot-style-preset-mediumGreen"]',
          )?.getAttribute("aria-checked"),
          bandedColumnsChecked: (
            document.querySelector(
              '[data-testid="pivot-style-option-bandedColumns"]',
            )
          )?.checked,
        });
      })()`,
      JSON.stringify({
        style: {
          styleId: "mediumGreen",
          showRowHeaders: true,
          showColumnHeaders: true,
          bandedRows: true,
          bandedColumns: true,
        },
        headerStyle: {
          styleId: "mediumGreen",
          role: "measureHeader",
          bodyRowIndex: -1,
        },
        bodyStyle: {
          role: "value",
          bodyRowIndex: 0,
          dataColumnIndex: 0,
          bandedRows: true,
          bandedColumns: true,
        },
        mediumSelected: "true",
        bandedColumnsChecked: true,
      }),
    );
    await captureFailure(view, "pivot-table-style-banding");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-table-style-banding-failure",
    );
    throw new Error(
      `Bun WebView PivotTable style test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("copies displayed PivotTable results as ordinary values in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "Units", "Sales"],
      ["East", "2", "20"],
      ["West", "3", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 2, 2);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const pivotTable = Object.values(engine.getPivotTables())[0];
      if (!pivotTable) throw new Error('Missing PivotTable');
      const updated = engine.updatePivotTableDefinition(pivotTable.id, {
        ...pivotTable.definition,
        measures: pivotTable.definition.measures.map((measure, index) =>
          index === 1
            ? { ...measure, displayFormat: '0.00' }
            : measure
        ),
      });
      if (!updated.ok) throw new Error('Failed to format PivotTable measure');
    })()`);
    await setSelection(view, 0, 0, 3, 2);
    await waitForGridKeyboardClipboardReady(view);

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
      const data = {};
      const event = new Event('copy', { bubbles: true, cancelable: true });
      Object.defineProperty(event, 'clipboardData', {
        value: {
          getData: (type) => data[type] ?? '',
          setData: (type, value) => {
            data[type] = value;
          },
        },
      });
      grid.focus();
      grid.dispatchEvent(event);
      window.__pivotClipboardData = data;
    })()`);

    const expectedText = [
      "Region\tSum of Units\tSum of Sales",
      "East\t2\t20.00",
      "West\t3\t30.00",
      "Grand Total\t5\t50.00",
    ].join("\n");
    await waitForExpression(
      view,
      `(() => {
        const data = window.__pivotClipboardData ?? {};
        const payload = JSON.parse(
          data['application/x-msheet'] ?? 'null',
        );
        const valueCell = payload?.clipboard?.cells?.['1,2'];
        return JSON.stringify({
          text: data['text/plain'] ?? null,
          mode: payload?.clipboardMode ?? null,
          input: valueCell?.input ?? null,
          valueText: valueCell?.valueText ?? null,
          source: valueCell?.materializedValue?.source ?? null,
        });
      })()`,
      JSON.stringify({
        text: expectedText,
        mode: "copy",
        input: "20",
        valueText: "20",
        source: {
          kind: "number",
          fractionDigits: 0,
          isPercent: false,
        },
      }),
    );

    await setSelection(view, 0, 5, 0, 5);
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
      const data = window.__pivotClipboardData ?? {};
      const event = new Event('paste', { bubbles: true, cancelable: true });
      Object.defineProperty(event, 'clipboardData', {
        value: {
          getData: (type) => data[type] ?? '',
          setData: () => {},
        },
      });
      grid.focus();
      grid.dispatchEvent(event);
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        if (!pivotTable) return 'missing';
        const header = engine.getCellData(pivotTable.sheetId, 0, 5);
        const value = engine.getCellData(pivotTable.sheetId, 1, 7);
        return JSON.stringify({
          headerInput: header?.input ?? null,
          headerValue: header?.value ?? null,
          valueInput: value?.input ?? null,
          valueDisplayFormat: value?.format?.displayFormat ?? null,
          isGenerated: !!engine.getPivotGeneratedCell(
            pivotTable.sheetId,
            1,
            7,
          ),
        });
      })()`,
      JSON.stringify({
        headerInput: "Region",
        headerValue: "Region",
        valueInput: "20",
        valueDisplayFormat: "0.00",
        isGenerated: false,
      }),
    );
    await captureFailure(view, "pivot-copy-as-values");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-copy-as-values-failure",
    );
    throw new Error(
      `Bun WebView PivotTable copy-as-values test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("keeps PivotTable field-menu keyboard focus contained and restores its trigger", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "Units", "Sales"],
      ["East", "2", "20"],
      ["West", "3", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 2, 2);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-header-anchor-0-0"]'))`,
      "true",
    );

    await view.click('[data-testid="pivot-table-field-header-anchor-0-0"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-grid-field-menu"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `String(!!document.activeElement?.closest('[data-testid="pivot-table-grid-field-menu"]'))`,
      "true",
    );

    await view.evaluate(`(() => {
      const cancel = document.querySelector(
        '[data-testid="pivot-table-grid-filter-cancel"]',
      );
      if (!(cancel instanceof HTMLButtonElement)) {
        throw new Error('Missing PivotTable field-menu cancel button');
      }
      cancel.focus();
    })()`);
    await pressKey(view, "Tab");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "pivot-table-grid-sort-ascending",
    );
    await view.evaluate(`(() => {
      const target = document.activeElement;
      if (!(target instanceof HTMLElement)) {
        throw new Error('Missing active PivotTable field-menu control');
      }
      target.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'Tab',
        code: 'Tab',
        shiftKey: true,
        bubbles: true,
        cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "pivot-table-grid-filter-cancel",
    );
    await captureFailure(view, "pivot-m3-review-keyboard-focus");

    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `JSON.stringify({
        menu: !!document.querySelector('[data-testid="pivot-table-grid-field-menu"]'),
        focus: document.activeElement?.getAttribute('data-testid') ?? '',
        headerId: document.querySelector(
          '[data-testid="pivot-table-field-header-anchor-0-0"]',
        )?.id ?? '',
      })`,
      JSON.stringify({
        menu: false,
        focus: "pivot-table-field-header-anchor-0-0",
        headerId: "pivot-table-field-header-0-0",
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-field-menu-keyboard-failure",
    );
    throw new Error(
      `Bun WebView PivotTable field-menu keyboard test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("creates a PivotTable and exposes its field list in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "Units", "Sales"],
      ["East", "2", "20"],
      ["West", "3", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    const replacementRows = [
      ["Sales", "Region", "Units"],
      ["50", "East", "5"],
      ["90", "West", "9"],
    ];
    for (let row = 0; row < replacementRows.length; row += 1) {
      for (let col = 0; col < replacementRows[row]!.length; col += 1) {
        await setCellInputFromStore(
          view,
          row,
          col + 4,
          replacementRows[row]![col]!,
        );
      }
    }
    await setSelection(view, 0, 0, 2, 2);

    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="pivot-table-source"]')?.textContent?.trim() ?? ''`,
      "=Sheet1!$A$1:$C$3",
    );

    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="sheet-tab"]').length)`,
      "2",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const targets = Array.from(
          document.querySelectorAll(
            '[data-testid^="pivot-actions-"], [data-testid^="pivot-configure-"]',
          ),
        );
        return String(
          targets.length > 0
            && targets.every((target) => {
              const rect = target.getBoundingClientRect();
              return rect.width >= 24 && rect.height >= 24;
            }),
        );
      })()`,
      "true",
    );
    await waitForExpression(
      view,
      `JSON.stringify({
        overlay: !!document.querySelector('[data-testid="pivot-table-grid-overlay"]'),
        outline: document.querySelectorAll('[data-testid="pivot-table-outline-frame"]').length,
        header: !!document.querySelector('[data-testid="pivot-table-field-header-anchor-0-0"]'),
      })`,
      JSON.stringify({ overlay: true, outline: 1, header: true }),
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="pivot-table-field-list"]')?.textContent?.includes('Sum of Sales') ? 'true' : 'false'`,
      "true",
    );
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
        return String(getCellData(sheet.id, 0, 0)?.value ?? '');
      })()`,
      "Region",
    );
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
        const value = getCellData(sheet.id, 1, 2)?.value;
        return value && typeof value === 'object' && 'value' in value
          ? String(value.value)
          : String(value ?? '');
      })()`,
      "20",
    );
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "A1",
    );

    await setSelectValueByTestId(
      view,
      "pivot-grand-total-mode",
      "off",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : null;
        return JSON.stringify({
          end: state?.region.range.end ?? null,
          mode: pivotTable?.definition.grandTotalMode ?? '',
          total: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 3, 0)?.value ?? null
            : null,
        });
      })()`,
      JSON.stringify({
        end: { row: 2, col: 2 },
        mode: "off",
        total: null,
      }),
    );
    await setSelectValueByTestId(
      view,
      "pivot-grand-total-mode",
      "rowsAndColumns",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : null;
        return JSON.stringify({
          end: state?.region.range.end ?? null,
          mode: pivotTable?.definition.grandTotalMode ?? '',
          total: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 3, 0)?.value ?? null
            : null,
        });
      })()`,
      JSON.stringify({
        end: { row: 3, col: 2 },
        mode: "rowsAndColumns",
        total: "Grand Total",
      }),
    );

    await view.click('[data-testid="pivot-table-field-header-anchor-0-0"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-grid-field-menu"]'))`,
      "true",
    );
    await view.click('[data-testid="pivot-table-grid-sort-descending"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const sheet = engine.getState().sheets[pivotTable?.sheetId ?? ''];
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          firstMember: sheet && pivotTable
            ? engine.getCellData(pivotTable.sheetId, 1, 0)?.value ?? null
            : null,
          sort: pivotTable?.definition.sort ?? [],
          selected: model?.areas.rows[0]?.sortOptionId ?? '',
        });
      })()`,
      JSON.stringify({
        firstMember: "West",
        sort: [{
          fieldId: "pivot-source-1:field:1",
          direction: "descending",
          by: { kind: "label" },
        }],
        selected: "label:descending",
      }),
    );

    await view.click('[data-testid="pivot-table-field-header-anchor-0-0"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-grid-field-menu"]'))`,
      "true",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-grid-label-filter",
      "beginsWith",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-label-filter-dialog"]'))`,
      "true",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-label-filter-value",
      "E",
    );
    await view.click('[data-testid="pivot-table-label-filter-apply"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          active: model?.areas.rows[0]?.labelFilter?.isActive ?? false,
          dialog: !!document.querySelector(
            '[data-testid="pivot-table-label-filter-dialog"]',
          ),
          filters: pivotTable?.definition.filters ?? [],
          firstMember: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 1, 0)?.value ?? null
            : null,
          gridFilters: model?.areas.filters.length ?? -1,
        });
      })()`,
      JSON.stringify({
        active: true,
        dialog: false,
        filters: [{
          id: "pivot-table-1:filter:1",
          kind: "label",
          fieldId: "pivot-source-1:field:1",
          operator: "beginsWith",
          value: "E",
        }],
        firstMember: "East",
        gridFilters: 0,
      }),
    );

    await view.click('[data-testid="pivot-table-field-header-anchor-0-0"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-grid-field-menu"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="pivot-table-grid-label-filter-summary"]')?.textContent?.trim() ?? ''`,
      "Label: Begins with “E”",
    );
    await view.click(
      '[data-testid="pivot-table-grid-clear-field-filter"]',
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        return JSON.stringify({
          active: document.querySelector(
            '[data-testid="pivot-table-field-header-anchor-0-0"]',
          )?.getAttribute('data-filter-active') ?? '',
          filters: pivotTable?.definition.filters ?? [],
          firstMember: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 1, 0)?.value ?? null
            : null,
        });
      })()`,
      JSON.stringify({
        active: "false",
        filters: [],
        firstMember: "West",
      }),
    );

    await view.click('[data-testid="pivot-table-field-header-anchor-0-0"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-grid-field-menu"]'))`,
      "true",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-grid-value-filter",
      "value:greaterThan",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-value-filter-dialog"]'))`,
      "true",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-value-filter-measure",
      "pivot-source-1:measure:2",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-value-filter-value",
      "20",
    );
    await view.click('[data-testid="pivot-table-value-filter-apply"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        const filter = pivotTable?.definition.filters.find(
          (candidate) => candidate.kind === 'value',
        );
        return JSON.stringify({
          active: model?.areas.rows[0]?.valueFilter?.isActive ?? false,
          dialog: !!document.querySelector(
            '[data-testid="pivot-table-value-filter-dialog"]',
          ),
          filter: filter ? {
            fieldId: filter.fieldId,
            kind: filter.kind,
            measureId: filter.measureId,
            operator: filter.operator,
          } : null,
          firstMember: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 1, 0)?.value ?? null
            : null,
          value: model?.areas.rows[0]?.valueFilter?.value ?? '',
        });
      })()`,
      JSON.stringify({
        active: true,
        dialog: false,
        filter: {
          fieldId: "pivot-source-1:field:1",
          kind: "value",
          measureId: "pivot-source-1:measure:2",
          operator: "greaterThan",
        },
        firstMember: "West",
        value: "20",
      }),
    );

    await view.click('[data-testid="pivot-table-field-header-anchor-0-0"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="pivot-table-grid-value-filter-summary"]')?.textContent?.trim() ?? ''`,
      "Value: Sum of Sales · Greater than 20",
    );
    await captureFailure(view, "pivot-m3-review-active-filter-summary");
    await view.click(
      '[data-testid="pivot-table-grid-clear-field-filter"]',
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        return JSON.stringify({
          active: document.querySelector(
            '[data-testid="pivot-table-field-header-anchor-0-0"]',
          )?.getAttribute('data-filter-active') ?? '',
          filters: pivotTable?.definition.filters ?? [],
        });
      })()`,
      JSON.stringify({
        active: "false",
        filters: [],
      }),
    );

    await view.click('[data-testid="pivot-table-field-header-anchor-0-0"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-grid-field-menu"]'))`,
      "true",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-grid-value-filter",
      "rank:bottom",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-rank-filter-dialog"]'))`,
      "true",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-rank-filter-count",
      "1",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-rank-filter-measure",
      "pivot-source-1:measure:2",
    );
    await view.click('[data-testid="pivot-table-rank-filter-apply"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        const filter = pivotTable?.definition.filters.find(
          (candidate) => candidate.kind === 'rank',
        );
        return JSON.stringify({
          active: model?.areas.rows[0]?.rankFilter?.isActive ?? false,
          dialog: !!document.querySelector(
            '[data-testid="pivot-table-rank-filter-dialog"]',
          ),
          filter: filter ? {
            count: filter.count,
            direction: filter.direction,
            fieldId: filter.fieldId,
            kind: filter.kind,
            measureId: filter.measureId,
          } : null,
          firstMember: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 1, 0)?.value ?? null
            : null,
        });
      })()`,
      JSON.stringify({
        active: true,
        dialog: false,
        filter: {
          count: 1,
          direction: "bottom",
          fieldId: "pivot-source-1:field:1",
          kind: "rank",
          measureId: "pivot-source-1:measure:2",
        },
        firstMember: "East",
      }),
    );

    await view.click('[data-testid="pivot-table-field-header-anchor-0-0"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="pivot-table-grid-rank-filter-summary"]')?.textContent?.trim() ?? ''`,
      "Rank: Bottom 1 items · Sum of Sales",
    );
    await view.click(
      '[data-testid="pivot-table-grid-clear-field-filter"]',
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        return JSON.stringify({
          active: document.querySelector(
            '[data-testid="pivot-table-field-header-anchor-0-0"]',
          )?.getAttribute('data-filter-active') ?? '',
          filters: pivotTable?.definition.filters ?? [],
        });
      })()`,
      JSON.stringify({
        active: "false",
        filters: [],
      }),
    );

    await view.click('[data-testid="pivot-table-field-header-anchor-0-0"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-grid-filter-search"]'))`,
      "true",
    );
    await view.click(
      '[data-testid="pivot-table-grid-filter-member-0"] input[type="checkbox"]',
    );
    await view.click('[data-testid="pivot-table-grid-filter-apply"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const filters = pivotTable?.definition.filters ?? [];
        const areas = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()?.areas;
        return JSON.stringify({
          active: document.querySelector(
            '[data-testid="pivot-table-field-header-anchor-0-0"]',
          )?.getAttribute('data-filter-active') ?? '',
          filter: filters[0] ?? null,
          firstMember: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 1, 0)?.value ?? null
            : null,
          reportFilters: areas?.filters.length ?? -1,
        });
      })()`,
      JSON.stringify({
        active: "true",
        filter: {
          id: "pivot-table-1:filter:1",
          kind: "axisItems",
          fieldId: "pivot-source-1:field:1",
          mode: "include",
          items: ["West"],
        },
        firstMember: "West",
        reportFilters: 0,
      }),
    );

    await view.click('[data-testid="pivot-table-field-header-anchor-0-0"]');
    await view.click(
      '[data-testid="pivot-table-grid-clear-field-filter"]',
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        return JSON.stringify({
          active: document.querySelector(
            '[data-testid="pivot-table-field-header-anchor-0-0"]',
          )?.getAttribute('data-filter-active') ?? '',
          filters: pivotTable?.definition.filters ?? [],
        });
      })()`,
      JSON.stringify({ active: "false", filters: [] }),
    );

    await pointerDragPivotField(
      view,
      "pivot-drag-item-pivot-source-1:field:1",
      "columns",
      0,
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const areas = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()?.areas;
        return JSON.stringify({
          rows: areas?.rows.map((item) => item.label) ?? [],
          columns: areas?.columns.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({ rows: [], columns: ["Region"] }),
    );

    await view.click(
      '[data-testid="pivot-actions-pivot-source-1:measure:2"]',
    );
    await waitForExpression(
      view,
      `(() => {
        const trigger = document.querySelector(
          '[data-testid="pivot-actions-pivot-source-1:measure:2"]',
        );
        const settings = document.querySelector(
          '[data-testid="pivot-caption-pivot-source-1:measure:2"]',
        );
        return JSON.stringify({
          expanded: trigger?.getAttribute('aria-expanded') ?? '',
          focused: document.activeElement === settings,
          menu: !!document.querySelector(
            '[data-testid="pivot-field-actions-menu-pivot-source-1:measure:2"]',
          ),
        });
      })()`,
      JSON.stringify({ expanded: "true", focused: true, menu: true }),
    );
    await clickButtonByLabel(
      view,
      "Value Field Settings for Sum of Sales",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-value-field-settings-dialog"]'))`,
      "true",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-measure-caption-input",
      "Net Sales",
    );
    await view.click('[data-testid="pivot-table-measure-caption-submit"]');
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const measure = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()
          ?.areas.values.find((item) => item.id === 'pivot-source-1:measure:2');
        return JSON.stringify({
          label: measure?.label ?? '',
          dialog: !!document.querySelector('[data-testid="pivot-table-value-field-settings-dialog"]'),
        });
      })()`,
      JSON.stringify({ label: "Net Sales", dialog: false }),
    );

    await view.click(
      '[data-testid="pivot-configure-pivot-source-1:measure:2"]',
    );
    await setSelectValueByTestId(
      view,
      "pivot-aggregation-pivot-source-1:measure:2",
      "average",
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const measure = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()
          ?.areas.values.find((item) => item.id === 'pivot-source-1:measure:2');
        return JSON.stringify({
          label: measure?.label ?? '',
          aggregation: measure?.aggregation ?? '',
        });
      })()`,
      JSON.stringify({ label: "Net Sales", aggregation: "average" }),
    );

    await pointerDragPivotField(
      view,
      "pivot-drag-field-pivot-source-1:field:1",
      "filters",
      0,
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        return binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()
          ?.areas.filters.map((item) => item.label).join(',') ?? '';
      })()`,
      "Region",
    );

    await view.click('[data-testid^="pivot-table-filter-anchor-"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-filter-menu"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        return JSON.stringify(binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getActiveGridFilterMenuTarget());
      })()`,
      JSON.stringify({
        fieldId: "pivot-source-1:field:1",
        filterId: "pivot-table-1:filter:1",
        pivotTableId: "pivot-table-1",
      }),
    );
    await view.click(
      '[data-testid="pivot-table-filter-member-1"] input[type="checkbox"]',
    );
    await view.click('[data-testid="pivot-table-filter-apply"]');
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const filter = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()
          ?.areas.filters[0]?.filter;
        return JSON.stringify({
          active: filter?.isActive ?? false,
          selected: filter?.selectedMemberKeys.length ?? 0,
        });
      })()`,
      JSON.stringify({ active: true, selected: 1 }),
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid^="pivot-table-filter-anchor-"]')
        ?.getAttribute('data-filter-active') ?? ''`,
      "true",
    );
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
        const value = getCellData(sheet.id, 2, 2)?.value;
        return value && typeof value === 'object' && 'value' in value
          ? String(value.value)
          : String(value ?? '');
      })()`,
      "20",
    );
    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector(
          '[data-testid="pivot-actions-pivot-table-1:filter:1"]',
        );
        return button?.getAttribute('data-filter-active') ?? '';
      })()`,
      "true",
    );

    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const sourceSheetId = runtime.getSpreadsheetRuntime()
        .engine.getState().sheetOrder[0];
      runtime.getSpreadsheetRuntime()
        .engine.setCellInput(sourceSheetId, 1, 2, '40');
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
        const value = getCellData(sheet.id, 2, 2)?.value;
        return value && typeof value === 'object' && 'value' in value
          ? String(value.value)
          : String(value ?? '');
      })()`,
      "20",
    );

    await view.click('[data-testid="pivot-table-command-trigger"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-command-menu"]'))`,
      "true",
    );
    await view.click('[data-testid="pivot-table-refresh"]');
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
        const value = getCellData(sheet.id, 2, 2)?.value;
        return value && typeof value === 'object' && 'value' in value
          ? String(value.value)
          : String(value ?? '');
      })()`,
      "40",
    );

    await view.click('[data-testid="pivot-table-command-trigger"]');
    await view.click('[data-testid="pivot-table-auto-refresh"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        return Object.values(runtime.getSpreadsheetRuntime().engine.getPivotSources())[0]
          ?.refreshPolicy ?? '';
      })()`,
      "onSourceChange",
    );
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const sourceSheetId = engine.getState().sheetOrder[0];
      engine.setCellInput(sourceSheetId, 1, 2, '45');
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
        const value = getCellData(sheet.id, 2, 2)?.value;
        return value && typeof value === 'object' && 'value' in value
          ? String(value.value)
          : String(value ?? '');
      })()`,
      "45",
    );
    await view.click('[data-testid="pivot-table-command-trigger"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="pivot-table-auto-refresh"]')
        ?.getAttribute('aria-checked') ?? ''`,
      "true",
    );
    await captureFailure(view, "pivot-source-auto-refresh");
    await view.click('[data-testid="pivot-table-auto-refresh"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        return Object.values(runtime.getSpreadsheetRuntime().engine.getPivotSources())[0]
          ?.refreshPolicy ?? '';
      })()`,
      "manual",
    );
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const sourceSheetId = engine.getState().sheetOrder[0];
      engine.setCellInput(sourceSheetId, 1, 2, '42');
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
        const value = getCellData(sheet.id, 2, 2)?.value;
        return value && typeof value === 'object' && 'value' in value
          ? String(value.value)
          : String(value ?? '');
      })()`,
      "45",
    );
    await view.click('[data-testid="pivot-table-command-trigger"]');
    await view.click('[data-testid="pivot-table-refresh-all"]');
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
        const value = getCellData(sheet.id, 2, 2)?.value;
        return value && typeof value === 'object' && 'value' in value
          ? String(value.value)
          : String(value ?? '');
      })()`,
      "42",
    );

    await view.click('[data-testid="pivot-table-command-trigger"]');
    await view.click('[data-testid="pivot-table-change-source"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="change-pivot-table-source-dialog"]'))`,
      "true",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-source-range",
      "E1:G3",
    );
    await view.click('[data-testid="change-pivot-table-source-submit"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const source = Object.values(engine.getPivotSources())[0];
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          label: model?.sourceLabel ?? '',
          range: source?.kind === 'range' ? source.range : null,
          revision: source?.revision ?? null,
          fieldIds: source?.kind === 'range' ? source.fieldIds : [],
          dialog: !!document.querySelector('[data-testid="change-pivot-table-source-dialog"]'),
        });
      })()`,
      JSON.stringify({
        label: "=Sheet1!$E$1:$G$3",
        range: {
          start: { row: 0, col: 4 },
          end: { row: 2, col: 6 },
        },
        revision: 5,
        fieldIds: [
          "pivot-source-1:field:3",
          "pivot-source-1:field:1",
          "pivot-source-1:field:2",
        ],
        dialog: false,
      }),
    );
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
        const value = getCellData(sheet.id, 2, 2)?.value;
        return value && typeof value === 'object' && 'value' in value
          ? String(value.value)
          : String(value ?? '');
      })()`,
      "50",
    );

    await view.click('[data-testid="pivot-table-command-trigger"]');
    await view.click('[data-testid="pivot-table-move"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="move-pivot-table-dialog"]'))`,
      "true",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-destination-sheet",
      "sheet_1",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-destination-anchor",
      "E6",
    );
    await view.click('[data-testid="move-pivot-table-submit"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const sheet = getActiveSheet();
        return JSON.stringify({
          activeSheet: sheet.name,
          anchor: pivotTable?.anchor ?? null,
          sheetId: pivotTable?.sheetId ?? null,
          generated: !!engine.getPivotGeneratedCell(sheet.id, 5, 4),
          dialog: !!document.querySelector('[data-testid="move-pivot-table-dialog"]'),
        });
      })()`,
      JSON.stringify({
        activeSheet: "Sheet1",
        anchor: { col: 4, row: 5 },
        sheetId: "sheet_1",
        generated: true,
        dialog: false,
      }),
    );

    await view.evaluate(`window.confirm = () => true`);
    await view.click('[data-testid="pivot-table-command-trigger"]');
    await view.click('[data-testid="pivot-table-delete"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        return JSON.stringify({
          panel: !!document.querySelector('[data-testid="pivot-table-field-list"]'),
          pivotTables: Object.keys(engine.getPivotTables()).length,
          sources: Object.keys(engine.getPivotSources()).length,
        });
      })()`,
      JSON.stringify({ panel: false, pivotTables: 0, sources: 0 }),
    );

    await view.evaluate(`(async () => {
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      binding.getSpreadsheetSessionRuntimeBinding().session.undo();
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
        const value = getCellData(sheet.id, 7, 6)?.value;
        return value && typeof value === 'object' && 'value' in value
          ? String(value.value)
          : String(value ?? '');
      })()`,
      "50",
    );

    await view.evaluate(`(async () => {
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      binding.getSpreadsheetSessionRuntimeBinding().session.redo();
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "false",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-pivot-table-failure");
    throw new Error(
      `Bun WebView PivotTable test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 35_000);
