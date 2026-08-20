import { test } from "bun:test";
import { captureFailure, clickCell, ensureWebviewTmpDir, navigateEnglishSpreadsheet, pressKey, rightClickCell, setCellInputFromStore, setSelection, waitForExpression, waitForGridLayoutReady } from "./harness";
import {
  clickButtonByLabel,
  clickButtonByText,
  configurePivotValueField,
  pointerDragPivotField,
  populateActivePivotWithAutomaticFields,
  setSelectValueByTestId,
  setTextInputByTestId,
} from "./smoke-test-helpers";

test("creates a PivotTable with every field area empty", async () => {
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
    await waitForExpression(
      view,
      `String(Array.from(document.querySelectorAll(
        '[role="dialog"][aria-label="Create PivotTable"] h3',
      )).some((heading) => heading.textContent?.trim() === 'Initial field layout'))`,
      "false",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const { engine, session } = runtime.getSpreadsheetRuntime();
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const model = session.pivotTables.getFieldListReadModel();
        const region = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)?.region
          : null;
        return JSON.stringify({
          areas: model
            ? Object.fromEntries(Object.entries(model.areas).map(
                ([area, items]) => [area, items.length],
              ))
            : null,
          fieldAreaItemCount: document.querySelectorAll(
            '[data-pivot-drop-item]',
          ).length,
          range: region?.range ?? null,
        });
      })()`,
      JSON.stringify({
        areas: { filters: 0, columns: 0, rows: 0, values: 0 },
        fieldAreaItemCount: 0,
        range: {
          start: { row: 0, col: 0 },
          end: { row: 0, col: 0 },
        },
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-empty-pivot-table-failure",
    );
    throw new Error(
      `Bun WebView empty PivotTable test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 35_000);

test("expands the destination worksheet when a PivotTable grows past its edge", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 700,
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
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      runtime.getSpreadsheetRuntime().engine.addSheet('Sibling');
    })()`);

    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.evaluate(`(() => {
      const options = document.querySelectorAll('input[name="pivot-destination"]');
      const existingSheet = options[1];
      if (!(existingSheet instanceof HTMLInputElement)) {
        throw new Error('Missing existing-worksheet destination option');
      }
      existingSheet.click();
    })()`);
    await setTextInputByTestId(view, "pivot-table-destination-anchor", "Z100");
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const { engine, session } = runtime.getSpreadsheetRuntime();
        const [targetSheetId, siblingSheetId] = engine.getState().sheetOrder;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const region = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)?.region
          : null;
        const targetSize = targetSheetId
          ? engine.getSheetGridSize(targetSheetId)
          : null;
        const siblingSize = siblingSheetId
          ? engine.getSheetGridSize(siblingSheetId)
          : null;
        const rendererSize = session.grid.getGridSize();
        return JSON.stringify({
          grewRows: !!region && !!targetSize
            && targetSize.rows === region.range.end.row + 1
            && targetSize.rows > 100,
          grewCols: !!region && !!targetSize
            && targetSize.cols === region.range.end.col + 1
            && targetSize.cols > 26,
          rendererMatches: !!targetSize
            && rendererSize.rows === targetSize.rows
            && rendererSize.cols === targetSize.cols,
          siblingSize,
        });
      })()`,
      JSON.stringify({
        grewRows: true,
        grewCols: true,
        rendererMatches: true,
        siblingSize: { rows: 100, cols: 26 },
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-sheet-expansion-failure",
    );
    throw new Error(
      `PivotTable sheet expansion WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("expands and collapses PivotTable row members in a real browser", async () => {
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
      ["Region", "City", "Sales"],
      ["East", "Boston", "20"],
      ["East", "Cambridge", "10"],
      ["West", "Miami", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 3, 2);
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
      `String(!!document.querySelector('[aria-label="Collapse East"]'))`,
      "true",
    );

    await view.click('[aria-label="Collapse East"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : null;
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        const hiddenChild = state?.result?.cells.find((cell) => (
          cell.coordinates.row.at(-1)?.value === 'Cambridge'
          && cell.coordinates.column.length === 0
        ));
        const button = document.querySelector('[aria-label="Expand East"]');
        const buttonRect = button instanceof HTMLButtonElement
          ? button.getBoundingClientRect()
          : null;
        const buttonIcon = button instanceof HTMLButtonElement
          ? button.querySelector(
              '[data-testid="pivot-table-member-expansion-icon"]',
            )
          : null;
        const collapsedIds = pivotTable?.definition.collapsedRowMemberIds ?? [];
        return JSON.stringify({
          collapsedCount: collapsedIds.length,
          collapsedIsEast: collapsedIds[0] === state?.result?.rowTree[0]?.id,
          end: state?.region?.range.end ?? null,
          parent: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 1, 0)?.value)
            : null,
          childCell: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 1, 1)?.value)
            : null,
          groupValue: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 1, 2)?.value)
            : null,
          nextParent: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 2, 0)?.value)
            : null,
          hiddenChildValue: plain(hiddenChild?.value),
          expandButton: button instanceof HTMLButtonElement
            ? button.getAttribute('aria-expanded')
            : null,
          buttonSize: buttonRect
            ? {
                height: Math.round(buttonRect.height),
                width: Math.round(buttonRect.width),
              }
            : null,
          buttonCornerRadius: button instanceof HTMLButtonElement
            ? getComputedStyle(button).borderTopLeftRadius
            : null,
          iconStrokeCount: buttonIcon?.childElementCount ?? 0,
        });
      })()`,
      JSON.stringify({
        collapsedCount: 1,
        collapsedIsEast: true,
        end: { row: 3, col: 2 },
        parent: "East",
        childCell: null,
        groupValue: 30,
        nextParent: "West",
        hiddenChildValue: 10,
        expandButton: "false",
        buttonSize: { height: 16, width: 16 },
        buttonCornerRadius: "0px",
        iconStrokeCount: 2,
      }),
    );
    await captureFailure(view, "pivot-row-member-collapsed");

    await view.click('[aria-label="Expand East"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        return JSON.stringify({
          collapsed: pivotTable?.definition.collapsedRowMemberIds ?? [],
          end: pivotTable
            ? engine.getPivotTableResultState(pivotTable.id)?.region.range.end
              ?? null
            : null,
          child: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 2, 1)?.value ?? null
            : null,
          collapseButton: !!document.querySelector(
            '[aria-label="Collapse East"]',
          ),
        });
      })()`,
      JSON.stringify({
        collapsed: [],
        end: { row: 4, col: 2 },
        child: "Cambridge",
        collapseButton: true,
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-row-member-collapse-failure",
    );
    throw new Error(
      `Bun WebView PivotTable row-member collapse test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("expands and collapses PivotTable column members in a real browser", async () => {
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
      ["Region", "Year", "Quarter", "Sales"],
      ["East", "FY25", "Q1", "20"],
      ["East", "FY25", "Q2", "10"],
      ["West", "FY25", "Q1", "5"],
      ["West", "FY26", "Q1", "7"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 4, 3);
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
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      const pivotTables = binding.getSpreadsheetSessionRuntimeBinding()
        .session.pivotTables;
      let model = pivotTables.getFieldListReadModel();
      const yearMove = model?.areas.rows
        .find((item) => item.fieldId === 'pivot-source-1:field:2')
        ?.moveCommands.find((option) => option.area === 'columns')?.command;
      if (!yearMove || !pivotTables.dispatchFieldCommand(yearMove).ok) {
        throw new Error('Expected Year to move to Columns');
      }
      model = pivotTables.getFieldListReadModel();
      const quarterMove = model?.areas.rows
        .find((item) => item.fieldId === 'pivot-source-1:field:3')
        ?.moveCommands.find((option) => option.area === 'columns')?.command;
      if (!quarterMove || !pivotTables.dispatchFieldCommand(quarterMove).ok) {
        throw new Error('Expected Quarter to move to Columns');
      }
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[aria-label="Collapse FY25"]'))`,
      "true",
    );

    await view.click('[aria-label="Collapse FY25"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : null;
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        const hiddenChild = state?.result?.cells.find((cell) => (
          cell.coordinates.row.some((member) => member.value === 'East')
          && cell.coordinates.column.at(-1)?.value === 'Q2'
        ));
        const button = document.querySelector('[aria-label="Expand FY25"]');
        const buttonRect = button instanceof HTMLButtonElement
          ? button.getBoundingClientRect()
          : null;
        const buttonIcon = button instanceof HTMLButtonElement
          ? button.querySelector(
              '[data-testid="pivot-table-member-expansion-icon"]',
            )
          : null;
        const collapsedIds =
          pivotTable?.definition.collapsedColumnMemberIds ?? [];
        return JSON.stringify({
          collapsedCount: collapsedIds.length,
          collapsedIsFy25:
            collapsedIds[0] === state?.result?.columnTree[0]?.id,
          end: state?.region?.range.end ?? null,
          parent: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 0, 1)?.value)
            : null,
          childCell: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 1, 1)?.value)
            : null,
          eastGroupValue: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 3, 1)?.value)
            : null,
          westGroupValue: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 4, 1)?.value)
            : null,
          hiddenChildValue: plain(hiddenChild?.value),
          expandButton: button instanceof HTMLButtonElement
            ? button.getAttribute('aria-expanded')
            : null,
          buttonAxis: button instanceof HTMLButtonElement
            ? button.getAttribute('data-member-axis')
            : null,
          buttonSize: buttonRect
            ? {
                height: Math.round(buttonRect.height),
                width: Math.round(buttonRect.width),
              }
            : null,
          buttonCornerRadius: button instanceof HTMLButtonElement
            ? getComputedStyle(button).borderTopLeftRadius
            : null,
          iconStrokeCount: buttonIcon?.childElementCount ?? 0,
        });
      })()`,
      JSON.stringify({
        collapsedCount: 1,
        collapsedIsFy25: true,
        end: { row: 5, col: 3 },
        parent: "FY25",
        childCell: null,
        eastGroupValue: 30,
        westGroupValue: 5,
        hiddenChildValue: 10,
        expandButton: "false",
        buttonAxis: "column",
        buttonSize: { height: 16, width: 16 },
        buttonCornerRadius: "0px",
        iconStrokeCount: 2,
      }),
    );
    await captureFailure(view, "pivot-column-member-collapsed");

    await view.click('[aria-label="Expand FY25"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        return JSON.stringify({
          collapsed: pivotTable?.definition.collapsedColumnMemberIds ?? [],
          end: pivotTable
            ? engine.getPivotTableResultState(pivotTable.id)?.region.range.end
              ?? null
            : null,
          child: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 1, 1)?.value ?? null
            : null,
          collapseButton: !!document.querySelector(
            '[aria-label="Collapse FY25"]',
          ),
        });
      })()`,
      JSON.stringify({
        collapsed: [],
        end: { row: 5, col: 4 },
        child: "Q1",
        collapseButton: true,
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-column-member-collapse-failure",
    );
    throw new Error(
      `Bun WebView PivotTable column-member collapse test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("keeps PivotTable value conditional formats attached to their semantic measure", async () => {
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
      ["Region", "City", "Sales"],
      ["East", "Boston", "20"],
      ["East", "Cambridge", "10"],
      ["West", "Miami", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 3, 2);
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
    await setSelectValueByTestId(view, "pivot-report-layout-mode", "compact");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        return Object.values(engine.getPivotTables())[0]?.definition.reportLayout ?? null;
      })()`,
      "compact",
    );
    await clickCell(view, 2, 1);
    await clickButtonByLabel(view, "Conditional formatting");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="complementary"][aria-label="Conditional formatting"]'))`,
      "true",
    );
    await clickButtonByLabel(view, "New rule");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="conditional-format-apply-scope"]'))`,
      "true",
    );
    await setSelectValueByTestId(
      view,
      "conditional-format-apply-scope",
      "pivotTableValues",
    );
    await waitForExpression(
      view,
      `JSON.stringify((() => {
        const range = document.querySelector('input[aria-label="Apply to range"]');
        const scope = document.querySelector('[data-testid="conditional-format-apply-scope"]');
        return {
          disabled: range instanceof HTMLInputElement ? range.disabled : false,
          label: scope instanceof HTMLSelectElement
            ? scope.selectedOptions[0]?.textContent?.trim() ?? ''
            : '',
        };
      })())`,
      JSON.stringify({
        disabled: true,
        label: "All cells showing Sum of Sales values in PivotTable1",
      }),
    );
    await clickButtonByText(view, "Add rule");

    const semanticCoverageExpression = `(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const pivotTable = Object.values(engine.getPivotTables())[0];
      const state = pivotTable
        ? engine.getPivotTableResultState(pivotTable.id)
        : null;
      const rule = pivotTable
        ? engine.getSheet(pivotTable.sheetId)?.conditionalFormats?.[0]
        : null;
      const semanticCells = (state?.layout?.cells ?? [])
        .filter((cell) => cell.coordinates?.measureId === rule?.scope?.measureId)
        .map((cell) => String(state.region.anchor.row + cell.offset.row)
          + ',' + String(state.region.anchor.col + cell.offset.col))
        .sort();
      const coveredCells = (rule?.ranges ?? []).flatMap((range) => {
        const cells = [];
        for (let row = range.start.row; row <= range.end.row; row += 1) {
          for (let col = range.start.col; col <= range.end.col; col += 1) {
            cells.push(String(row) + ',' + String(col));
          }
        }
        return cells;
      }).sort();
      return JSON.stringify({
        layout: pivotTable?.definition.reportLayout ?? null,
        scope: rule?.scope ?? null,
        coverageMatches: JSON.stringify(coveredCells) === JSON.stringify(semanticCells),
      });
    })()`;
    await waitForExpression(
      view,
      semanticCoverageExpression,
      JSON.stringify({
        layout: "compact",
        scope: {
          kind: "pivotTableValues",
          pivotTableId: "pivot-table-1",
          measureId: "pivot-source-1:measure:1",
        },
        coverageMatches: true,
      }),
    );

    await view.evaluate(`(async () => {
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      const pivotTables = binding.getSpreadsheetSessionRuntimeBinding().session.pivotTables;
      const model = pivotTables.getFieldListReadModel();
      if (!model) throw new Error('Missing PivotTable field-list read model');
      const result = pivotTables.dispatchCommand({
        kind: 'setPivotTableReportLayout',
        pivotTableId: model.pivotTableId,
        layout: 'tabular',
      });
      if (!result.ok) throw new Error('Failed to switch PivotTable layout');
    })()`);
    await waitForExpression(
      view,
      semanticCoverageExpression,
      JSON.stringify({
        layout: "tabular",
        scope: {
          kind: "pivotTableValues",
          pivotTableId: "pivot-table-1",
          measureId: "pivot-source-1:measure:1",
        },
        coverageMatches: true,
      }),
    );
    await captureFailure(view, "pivot-conditional-format-semantic-scope");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-conditional-format-scope-failure",
    );
    throw new Error(
      `Bun WebView PivotTable conditional-format scope test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("selects semantic PivotTable values across report-layout changes", async () => {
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
      ["Region", "City", "Sales"],
      ["East", "Boston", "20"],
      ["East", "Cambridge", "10"],
      ["West", "Miami", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 3, 2);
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

    const selectionExpression = `(async () => {
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      return JSON.stringify(binding.getSpreadsheetSessionRuntimeBinding().session.getState().selection);
    })()`;
    await rightClickCell(view, 1, 2);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-context-menu-select-pivot-trigger"]'))`,
      "true",
    );
    await view.click('[data-testid="grid-context-menu-select-pivot-trigger"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-context-menu-select-pivot"]'))`,
      "true",
    );
    await view.click('[data-testid="grid-context-menu-select-pivot-values"]');
    await waitForExpression(
      view,
      selectionExpression,
      JSON.stringify({
        activeCell: { row: 1, col: 2 },
        ranges: [{ start: { row: 1, col: 2 }, end: { row: 4, col: 2 } }],
      }),
    );

    await setSelectValueByTestId(view, "pivot-report-layout-mode", "compact");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        return Object.values(engine.getPivotTables())[0]?.definition.reportLayout ?? null;
      })()`,
      "compact",
    );
    await rightClickCell(view, 2, 1);
    await view.click('[data-testid="grid-context-menu-select-pivot-trigger"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-context-menu-select-pivot"]'))`,
      "true",
    );
    await view.click('[data-testid="grid-context-menu-select-pivot-values"]');
    await waitForExpression(
      view,
      selectionExpression,
      JSON.stringify({
        activeCell: { row: 2, col: 1 },
        ranges: [
          { start: { row: 2, col: 1 }, end: { row: 3, col: 1 } },
          { start: { row: 5, col: 1 }, end: { row: 6, col: 1 } },
        ],
      }),
    );
    await captureFailure(view, "pivot-semantic-values-selection");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-semantic-selection-failure",
    );
    throw new Error(
      `Bun WebView PivotTable semantic selection test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("duplicates a PivotTable as an independent report with a shared source", async () => {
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

    await clickButtonByLabel(view, "PivotTable actions");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-duplicate"]'))`,
      "true",
    );
    await view.click('[data-testid="pivot-table-duplicate"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="duplicate-pivot-table-dialog"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="pivot-table-destination-anchor"]')?.value ?? ''`,
      "A6",
    );
    await view.click('[data-testid="duplicate-pivot-table-submit"]');

    const reportIdentityExpression = `(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      return JSON.stringify({
        reports: Object.values(engine.getPivotTables()).map((pivotTable) => ({
          id: pivotTable.id,
          name: pivotTable.name,
          sourceId: pivotTable.sourceId,
          anchor: {
            row: pivotTable.anchor.row,
            col: pivotTable.anchor.col,
          },
          layout: pivotTable.definition.reportLayout,
        })),
        sourceCount: Object.keys(engine.getPivotSources()).length,
      });
    })()`;
    await waitForExpression(
      view,
      reportIdentityExpression,
      JSON.stringify({
        reports: [
          {
            id: "pivot-table-1",
            name: "PivotTable1",
            sourceId: "pivot-source-1",
            anchor: { row: 0, col: 0 },
            layout: "tabular",
          },
          {
            id: "pivot-table-2",
            name: "PivotTable2",
            sourceId: "pivot-source-1",
            anchor: { row: 5, col: 0 },
            layout: "tabular",
          },
        ],
        sourceCount: 1,
      }),
    );

    await setSelectValueByTestId(view, "pivot-report-layout-mode", "compact");
    await waitForExpression(
      view,
      reportIdentityExpression,
      JSON.stringify({
        reports: [
          {
            id: "pivot-table-1",
            name: "PivotTable1",
            sourceId: "pivot-source-1",
            anchor: { row: 0, col: 0 },
            layout: "tabular",
          },
          {
            id: "pivot-table-2",
            name: "PivotTable2",
            sourceId: "pivot-source-1",
            anchor: { row: 5, col: 0 },
            layout: "compact",
          },
        ],
        sourceCount: 1,
      }),
    );
    await captureFailure(view, "pivot-duplicate-shared-source");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-duplicate-failure",
    );
    throw new Error(
      `Bun WebView PivotTable duplicate test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("switches PivotTable report layouts in a real browser", async () => {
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
      ["Region", "City", "Sales"],
      ["East", "Boston", "20"],
      ["East", "Cambridge", "10"],
      ["West", "Miami", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 3, 2);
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

    await setSelectValueByTestId(
      view,
      "pivot-report-layout-mode",
      "compact",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const select = document.querySelector(
          '[data-testid="pivot-report-layout-mode"]',
        );
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        return JSON.stringify({
          end: pivotTable
            ? engine.getPivotTableResultState(pivotTable.id)?.region.range.end
              ?? null
            : null,
          layout: pivotTable?.definition.reportLayout ?? null,
          mode: select instanceof HTMLSelectElement ? select.value : '',
          header: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 0, 0)?.value)
            : null,
          group: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 1, 0)?.value)
            : null,
          child: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 2, 0)?.value)
            : null,
          indent: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 2, 0)?.format?.indent
              ?? 0
            : 0,
          value: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 2, 1)?.value)
            : null,
        });
      })()`,
      JSON.stringify({
        end: { row: 6, col: 1 },
        layout: "compact",
        mode: "compact",
        header: "Row Labels",
        group: "East",
        child: "Boston",
        indent: 3,
        value: 20,
      }),
    );
    await captureFailure(view, "pivot-report-layout-compact");

    await setSelectValueByTestId(
      view,
      "pivot-report-layout-mode",
      "outline",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        return JSON.stringify({
          end: pivotTable
            ? engine.getPivotTableResultState(pivotTable.id)?.region.range.end
              ?? null
            : null,
          layout: pivotTable?.definition.reportLayout ?? null,
          group: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 1, 0)?.value)
            : null,
          child: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 2, 1)?.value)
            : null,
          value: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 2, 2)?.value)
            : null,
        });
      })()`,
      JSON.stringify({
        end: { row: 6, col: 2 },
        layout: "outline",
        group: "East",
        child: "Boston",
        value: 20,
      }),
    );

    await setSelectValueByTestId(
      view,
      "pivot-report-layout-mode",
      "tabular",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const value = pivotTable
          ? engine.getCellData(pivotTable.sheetId, 1, 2)?.value ?? null
          : null;
        return JSON.stringify({
          end: pivotTable
            ? engine.getPivotTableResultState(pivotTable.id)?.region.range.end
              ?? null
            : null,
          layout: pivotTable?.definition.reportLayout ?? null,
          member: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 1, 1)?.value ?? null
            : null,
          value: value && typeof value === 'object' && 'value' in value
            ? Number(value.value)
            : value,
        });
      })()`,
      JSON.stringify({
        end: { row: 4, col: 2 },
        layout: "tabular",
        member: "Boston",
        value: 20,
      }),
    );

    await setSelectValueByTestId(
      view,
      "pivot-repeat-item-labels-mode",
      "doNotRepeat",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const select = document.querySelector(
          '[data-testid="pivot-repeat-item-labels-mode"]',
        );
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        const valueCell = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)?.layout.cells.find(
              (cell) => cell.offset.row === 2 && cell.offset.col === 2,
            )
          : null;
        return JSON.stringify({
          end: pivotTable
            ? engine.getPivotTableResultState(pivotTable.id)?.region.range.end
              ?? null
            : null,
          repeat: pivotTable?.definition.repeatItemLabels ?? null,
          mode: select instanceof HTMLSelectElement ? select.value : '',
          firstParent: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 1, 0)?.value)
            : null,
          repeatedParent: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 2, 0)?.value)
            : null,
          child: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 2, 1)?.value)
            : null,
          value: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 2, 2)?.value)
            : null,
          coordinates: valueCell?.coordinates?.row.map(
            (member) => member.value,
          ) ?? null,
        });
      })()`,
      JSON.stringify({
        end: { row: 4, col: 2 },
        repeat: false,
        mode: "doNotRepeat",
        firstParent: "East",
        repeatedParent: null,
        child: "Cambridge",
        value: 10,
        coordinates: ["East", "Cambridge"],
      }),
    );
    await captureFailure(view, "pivot-repeat-item-labels");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-report-layout-failure",
    );
    throw new Error(
      `Bun WebView PivotTable report-layout test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("adds the same source field as independent PivotTable value measures", async () => {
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
    await waitForExpression(
      view,
      `(() => {
        const select = document.querySelector(
          '[data-testid="pivot-add-pivot-source-1\\\\:field\\\\:3"]',
        );
        return select instanceof HTMLSelectElement
          ? Array.from(select.options).map((option) => option.text).join('|')
          : '';
      })()`,
      "Add to…|Filters|Columns|Rows|Values (add another)",
    );

    await setSelectValueByTestId(
      view,
      "pivot-add-pivot-source-1:field:3",
      "values",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        return JSON.stringify({
          busy: document.querySelector(
            '[data-testid="pivot-table-field-list"]',
          )?.getAttribute('aria-busy'),
          end: pivotTable
            ? engine.getPivotTableResultState(pivotTable.id)?.region.range.end
              ?? null
            : null,
          measures: pivotTable?.definition.measures.map((measure) => ({
            id: measure.id,
            sourceFieldId: measure.sourceFieldId,
            caption: measure.caption,
            summarizeBy: measure.summarizeBy,
          })) ?? [],
          header: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 0, 3)?.value)
            : null,
          value: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 1, 3)?.value)
            : null,
        });
      })()`,
      JSON.stringify({
        busy: "false",
        end: { row: 3, col: 3 },
        measures: [
          {
            id: "pivot-source-1:measure:1",
            sourceFieldId: "pivot-source-1:field:2",
            caption: "Sum of Units",
            summarizeBy: "sum",
          },
          {
            id: "pivot-source-1:measure:2",
            sourceFieldId: "pivot-source-1:field:3",
            caption: "Sum of Sales",
            summarizeBy: "sum",
          },
          {
            id: "pivot-source-1:measure:3",
            sourceFieldId: "pivot-source-1:field:3",
            caption: "Sum of Sales2",
            summarizeBy: "sum",
          },
        ],
        header: "Sum of Sales2",
        value: 20,
      }),
    );

    await clickButtonByLabel(
      view,
      "Value Field Settings for Sum of Sales2",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[data-testid="pivot-table-value-field-settings-dialog"]',
      ))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "pivot-table-measure-caption-input",
    );
    await view.evaluate(`(() => {
      const save = document.querySelector(
        '[data-testid="pivot-table-measure-caption-submit"]',
      );
      if (!(save instanceof HTMLButtonElement)) {
        throw new Error('Missing Value Field Settings save button');
      }
      save.focus();
    })()`);
    await pressKey(view, "Tab");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "pivot-table-measure-caption-input",
    );
    await view.evaluate(`(() => {
      const target = document.activeElement;
      if (!(target instanceof HTMLElement)) {
        throw new Error('Missing active Value Field Settings control');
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
      "pivot-table-measure-caption-submit",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-measure-caption-input",
      "% of Grand Total",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-show-values-as",
      "percentOfGrandTotal",
    );
    await view.click('[data-testid="pivot-table-measure-caption-submit"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        const cell = (row, col) => pivotTable
          ? engine.getCellData(pivotTable.sheetId, row, col)
          : null;
        return JSON.stringify({
          dialogOpen: !!document.querySelector(
            '[data-testid="pivot-table-value-field-settings-dialog"]',
          ),
          busy: document.querySelector(
            '[data-testid="pivot-table-field-list"]',
          )?.getAttribute('aria-busy'),
          measure: pivotTable?.definition.measures[2] ?? null,
          rawEast: plain(cell(1, 2)?.value),
          percentEast: plain(cell(1, 3)?.value),
          percentWest: plain(cell(2, 3)?.value),
          percentGrandTotal: plain(cell(3, 3)?.value),
          displayFormat: cell(1, 3)?.format?.displayFormat ?? null,
        });
      })()`,
      JSON.stringify({
        dialogOpen: false,
        busy: "false",
        measure: {
          id: "pivot-source-1:measure:3",
          sourceFieldId: "pivot-source-1:field:3",
          caption: "% of Grand Total",
          summarizeBy: "sum",
          displayFormat: "0.00%",
          valueCalculation: { kind: "percentOfGrandTotal" },
        },
        rawEast: 20,
        percentEast: 0.4,
        percentWest: 0.6,
        percentGrandTotal: 1,
        displayFormat: "0.00%",
      }),
    );

    await clickButtonByLabel(
      view,
      "Value Field Settings for % of Grand Total",
    );
    await waitForExpression(
      view,
      `(() => {
        const dialog = document.querySelector(
          '[data-testid="pivot-table-value-field-settings-dialog"]',
        );
        const selector = dialog?.querySelector(
          '[data-testid="pivot-table-show-values-as"]',
        );
        const format = dialog?.querySelector(
          '[data-testid="pivot-table-measure-display-format-button"]',
        );
        return JSON.stringify({
          showValuesAs: selector instanceof HTMLSelectElement
            ? selector.value
            : null,
          format: format?.textContent?.trim() ?? null,
        });
      })()`,
      JSON.stringify({
        showValuesAs: "percentOfGrandTotal",
        format: "123Percent",
      }),
    );
    await captureFailure(view, "pivot-percent-of-grand-total");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-percent-of-grand-total-failure",
    );
    throw new Error(
      `Bun WebView Percent of Grand Total test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("shows PivotTable values as percent of row and column totals", async () => {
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
      ["Region", "Product", "Sales"],
      ["East", "A", "20"],
      ["East", "B", "30"],
      ["West", "A", "50"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 3, 2);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[role="dialog"][aria-label="Create PivotTable"]',
      ))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[data-testid="pivot-table-field-list"]',
      ))`,
      "true",
    );

    await pointerDragPivotField(
      view,
      "pivot-drag-item-pivot-source-1:field:2",
      "columns",
      0,
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          rows: model?.areas.rows.map((item) => item.label) ?? [],
          columns: model?.areas.columns.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({
        busy: false,
        rows: ["Region"],
        columns: ["Product"],
      }),
    );

    await setSelectValueByTestId(
      view,
      "pivot-add-pivot-source-1:field:3",
      "values",
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          values: model?.areas.values.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({
        busy: false,
        values: ["Sum of Sales", "Sum of Sales2"],
      }),
    );
    await setSelectValueByTestId(
      view,
      "pivot-add-pivot-source-1:field:3",
      "values",
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          values: model?.areas.values.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({
        busy: false,
        values: ["Sum of Sales", "Sum of Sales2", "Sum of Sales3"],
      }),
    );

    await clickButtonByLabel(
      view,
      "Value Field Settings for Sum of Sales2",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-measure-caption-input",
      "% of Row Total",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-show-values-as",
      "percentOfRowTotal",
    );
    await view.click('[data-testid="pivot-table-measure-caption-submit"]');
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          dialogOpen: !!document.querySelector(
            '[data-testid="pivot-table-value-field-settings-dialog"]',
          ),
          busy: model?.isComputing ?? null,
          values: model?.areas.values.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({
        dialogOpen: false,
        busy: false,
        values: ["Sum of Sales", "% of Row Total", "Sum of Sales3"],
      }),
    );

    await clickButtonByLabel(
      view,
      "Value Field Settings for Sum of Sales3",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-measure-caption-input",
      "% of Column Total",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-show-values-as",
      "percentOfColumnTotal",
    );
    await view.click('[data-testid="pivot-table-measure-caption-submit"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const result = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)?.result
          : null;
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        const rounded = (value) => {
          const number = plain(value);
          return typeof number === 'number'
            ? Math.round(number * 1_000_000) / 1_000_000
            : number;
        };
        const findValue = (measureId, row, column, role) => {
          const cell = result?.cells.find((candidate) => (
            candidate.coordinates.measureId === measureId
            && (!role || candidate.role === role)
            && JSON.stringify(
              candidate.coordinates.row.map((member) => member.value),
            ) === JSON.stringify(row)
            && JSON.stringify(
              candidate.coordinates.column.map((member) => member.value),
            ) === JSON.stringify(column)
          ));
          return rounded(cell?.value ?? null);
        };
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          dialogOpen: !!document.querySelector(
            '[data-testid="pivot-table-value-field-settings-dialog"]',
          ),
          busy: model?.isComputing ?? null,
          measures: pivotTable?.definition.measures ?? [],
          rawEastA: findValue(
            'pivot-source-1:measure:1',
            ['East'],
            ['A'],
          ),
          rowEastA: findValue(
            'pivot-source-1:measure:2',
            ['East'],
            ['A'],
          ),
          rowEastB: findValue(
            'pivot-source-1:measure:2',
            ['East'],
            ['B'],
          ),
          rowWestA: findValue(
            'pivot-source-1:measure:2',
            ['West'],
            ['A'],
          ),
          rowGrandEast: findValue(
            'pivot-source-1:measure:2',
            ['East'],
            [],
            'rowGrandTotal',
          ),
          columnEastA: findValue(
            'pivot-source-1:measure:3',
            ['East'],
            ['A'],
          ),
          columnWestA: findValue(
            'pivot-source-1:measure:3',
            ['West'],
            ['A'],
          ),
          columnEastB: findValue(
            'pivot-source-1:measure:3',
            ['East'],
            ['B'],
          ),
          columnGrandA: findValue(
            'pivot-source-1:measure:3',
            [],
            ['A'],
            'columnGrandTotal',
          ),
        });
      })()`,
      JSON.stringify({
        dialogOpen: false,
        busy: false,
        measures: [
          {
            id: "pivot-source-1:measure:1",
            sourceFieldId: "pivot-source-1:field:3",
            caption: "Sum of Sales",
            summarizeBy: "sum",
          },
          {
            id: "pivot-source-1:measure:2",
            sourceFieldId: "pivot-source-1:field:3",
            caption: "% of Row Total",
            summarizeBy: "sum",
            displayFormat: "0.00%",
            valueCalculation: { kind: "percentOfRowTotal" },
          },
          {
            id: "pivot-source-1:measure:3",
            sourceFieldId: "pivot-source-1:field:3",
            caption: "% of Column Total",
            summarizeBy: "sum",
            displayFormat: "0.00%",
            valueCalculation: { kind: "percentOfColumnTotal" },
          },
        ],
        rawEastA: 20,
        rowEastA: 0.4,
        rowEastB: 0.6,
        rowWestA: 1,
        rowGrandEast: 1,
        columnEastA: 0.285714,
        columnWestA: 0.714286,
        columnEastB: 1,
        columnGrandA: 1,
      }),
    );

    await clickButtonByLabel(
      view,
      "Value Field Settings for % of Row Total",
    );
    await waitForExpression(
      view,
      `(() => {
        const selector = document.querySelector(
          '[data-testid="pivot-table-show-values-as"]',
        );
        return JSON.stringify({
          value: selector instanceof HTMLSelectElement
            ? selector.value
            : null,
          options: selector instanceof HTMLSelectElement
            ? Array.from(selector.options)
                .map((option) => option.text)
                .join('|')
            : null,
        });
      })()`,
      JSON.stringify({
        value: "percentOfRowTotal",
        options: [
          "No calculation",
          "% of Grand Total",
          "% of Row Total",
          "% of Column Total",
          "% of Parent Row Total",
          "% of Parent Column Total",
          "Difference From",
          "% Difference From",
          "Running Total",
          "% Running Total",
          "Rank Smallest to Largest",
          "Rank Largest to Smallest",
        ].join("|"),
      }),
    );
    await captureFailure(view, "pivot-percent-row-column-totals");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-percent-row-column-totals-failure",
    );
    throw new Error(
      `Bun WebView PivotTable row/column percentage test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("shows PivotTable values as percent of parent row and column totals", async () => {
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
      ["Region", "City", "Year", "Quarter", "Sales"],
      ["East", "Boston", "FY25", "Q1", "10"],
      ["East", "Boston", "FY25", "Q2", "30"],
      ["East", "Boston", "FY26", "Q1", "10"],
      ["East", "Cambridge", "FY25", "Q1", "10"],
      ["West", "Miami", "FY25", "Q1", "40"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 5, 4);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[role="dialog"][aria-label="Create PivotTable"]',
      ))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[data-testid="pivot-table-field-list"]',
      ))`,
      "true",
    );

    await pointerDragPivotField(
      view,
      "pivot-drag-item-pivot-source-1:field:3",
      "columns",
      0,
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          rows: model?.areas.rows.map((item) => item.label) ?? [],
          columns: model?.areas.columns.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({
        busy: false,
        rows: ["Region", "City", "Quarter"],
        columns: ["Year"],
      }),
    );
    await pointerDragPivotField(
      view,
      "pivot-drag-item-pivot-source-1:field:4",
      "columns",
      1,
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          rows: model?.areas.rows.map((item) => item.label) ?? [],
          columns: model?.areas.columns.map((item) => item.label) ?? [],
          values: model?.areas.values.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({
        busy: false,
        rows: ["Region", "City"],
        columns: ["Year", "Quarter"],
        values: ["Sum of Sales"],
      }),
    );

    await setSelectValueByTestId(
      view,
      "pivot-add-pivot-source-1:field:5",
      "values",
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          values: model?.areas.values.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({
        busy: false,
        values: ["Sum of Sales", "Sum of Sales2"],
      }),
    );
    await setSelectValueByTestId(
      view,
      "pivot-add-pivot-source-1:field:5",
      "values",
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          values: model?.areas.values.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({
        busy: false,
        values: ["Sum of Sales", "Sum of Sales2", "Sum of Sales3"],
      }),
    );

    await configurePivotValueField(
      view,
      "Sum of Sales2",
      "% of Parent Row Total",
      "percentOfParentRowTotal",
    );
    await configurePivotValueField(
      view,
      "Sum of Sales3",
      "% of Parent Column Total",
      "percentOfParentColumnTotal",
    );

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const result = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)?.result
          : null;
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        const rounded = (value) => {
          const number = plain(value);
          return typeof number === 'number'
            ? Math.round(number * 1_000_000) / 1_000_000
            : number;
        };
        const hasCoordinates = (cell, measureId, row, column) => (
          cell.coordinates.measureId === measureId
          && JSON.stringify(
            cell.coordinates.row.map((member) => member.value),
          ) === JSON.stringify(row)
          && JSON.stringify(
            cell.coordinates.column.map((member) => member.value),
          ) === JSON.stringify(column)
        );
        const findValue = (measureId, row, column, role) => {
          const cell = result?.cells.find((candidate) => (
            hasCoordinates(candidate, measureId, row, column)
            && (!role || candidate.role === role)
          ));
          return rounded(cell?.value ?? null);
        };
        const findGroupValue = (measureId, row, column) => {
          const cell = result?.groupCells.find((candidate) => (
            hasCoordinates(candidate, measureId, row, column)
          ));
          return rounded(cell?.value ?? null);
        };
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          definition: pivotTable
            ? {
                rows: pivotTable.definition.rowFieldIds,
                columns: pivotTable.definition.columnFieldIds,
                measures: pivotTable.definition.measures,
              }
            : null,
          rawBostonQ1: findValue(
            'pivot-source-1:measure:1',
            ['East', 'Boston'],
            ['FY25', 'Q1'],
          ),
          parentRowBostonQ1: findValue(
            'pivot-source-1:measure:2',
            ['East', 'Boston'],
            ['FY25', 'Q1'],
          ),
          parentColumnBostonQ1: findValue(
            'pivot-source-1:measure:3',
            ['East', 'Boston'],
            ['FY25', 'Q1'],
          ),
          parentRowBostonGrand: findValue(
            'pivot-source-1:measure:2',
            ['East', 'Boston'],
            [],
            'rowGrandTotal',
          ),
          parentColumnQ1Grand: findValue(
            'pivot-source-1:measure:3',
            [],
            ['FY25', 'Q1'],
            'columnGrandTotal',
          ),
          parentRowEastFy25Group: findGroupValue(
            'pivot-source-1:measure:2',
            ['East'],
            ['FY25'],
          ),
          parentColumnEastFy25Group: findGroupValue(
            'pivot-source-1:measure:3',
            ['East'],
            ['FY25'],
          ),
        });
      })()`,
      JSON.stringify({
        busy: false,
        definition: {
          rows: [
            "pivot-source-1:field:1",
            "pivot-source-1:field:2",
          ],
          columns: [
            "pivot-source-1:field:3",
            "pivot-source-1:field:4",
          ],
          measures: [
            {
              id: "pivot-source-1:measure:1",
              sourceFieldId: "pivot-source-1:field:5",
              caption: "Sum of Sales",
              summarizeBy: "sum",
            },
            {
              id: "pivot-source-1:measure:2",
              sourceFieldId: "pivot-source-1:field:5",
              caption: "% of Parent Row Total",
              summarizeBy: "sum",
              displayFormat: "0.00%",
              valueCalculation: { kind: "percentOfParentRowTotal" },
            },
            {
              id: "pivot-source-1:measure:3",
              sourceFieldId: "pivot-source-1:field:5",
              caption: "% of Parent Column Total",
              summarizeBy: "sum",
              displayFormat: "0.00%",
              valueCalculation: { kind: "percentOfParentColumnTotal" },
            },
          ],
        },
        rawBostonQ1: 10,
        parentRowBostonQ1: 0.5,
        parentColumnBostonQ1: 0.25,
        parentRowBostonGrand: 0.833333,
        parentColumnQ1Grand: 0.666667,
        parentRowEastFy25Group: 0.555556,
        parentColumnEastFy25Group: 0.833333,
      }),
    );

    await clickButtonByLabel(
      view,
      "Value Field Settings for % of Parent Row Total",
    );
    await waitForExpression(
      view,
      `(() => {
        const selector = document.querySelector(
          '[data-testid="pivot-table-show-values-as"]',
        );
        return JSON.stringify({
          value: selector instanceof HTMLSelectElement
            ? selector.value
            : null,
          options: selector instanceof HTMLSelectElement
            ? Array.from(selector.options)
                .map((option) => option.text)
                .join('|')
            : null,
        });
      })()`,
      JSON.stringify({
        value: "percentOfParentRowTotal",
        options: [
          "No calculation",
          "% of Grand Total",
          "% of Row Total",
          "% of Column Total",
          "% of Parent Row Total",
          "% of Parent Column Total",
          "Difference From",
          "% Difference From",
          "Running Total",
          "% Running Total",
          "Rank Smallest to Largest",
          "Rank Largest to Smallest",
        ].join("|"),
      }),
    );
    await captureFailure(view, "pivot-percent-parent-row-column-totals");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-percent-parent-row-column-totals-failure",
    );
    throw new Error(
      `Bun WebView PivotTable parent percentage test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);
