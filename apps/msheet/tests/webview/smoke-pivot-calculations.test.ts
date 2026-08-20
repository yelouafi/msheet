import { test } from "bun:test";
import { captureFailure, ensureWebviewTmpDir, navigateEnglishSpreadsheet, rightClickCell, setCellInputFromStore, setSelection, waitForExpression, waitForGridLayoutReady } from "./harness";
import {
  clickButtonByLabel,
  populateActivePivotWithAutomaticFields,
  setSelectValueByTestId,
  setTextInputByTestId,
} from "./smoke-test-helpers";

test("calculates PivotTable base-field modes in a worker and exposes shared controls", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(() => {
      const nativePostMessage = Worker.prototype.postMessage;
      window.__pivotWorkerRequests = 0;
      Worker.prototype.postMessage = function (...args) {
        window.__pivotWorkerRequests += 1;
        return nativePostMessage.apply(this, args);
      };
    })()`);

    const rows = [
      ["Region", "Sales"],
      ["East", "20"],
      ["West", "30"],
      ["North", "10"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 3, 1);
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
    await setSelectValueByTestId(
      view,
      "pivot-add-pivot-source-1:field:2",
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

    await clickButtonByLabel(
      view,
      "Value Field Settings for Sum of Sales2",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-measure-caption-input",
      "Difference From Previous",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-show-values-as",
      "differenceFrom",
    );
    await waitForExpression(
      view,
      `(() => {
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        return JSON.stringify({
          field: baseField instanceof HTMLSelectElement
            ? baseField.value
            : null,
          item: baseItem instanceof HTMLSelectElement
            ? baseItem.value
            : null,
          items: baseItem instanceof HTMLSelectElement
            ? Array.from(baseItem.options).map((option) => option.text)
            : [],
        });
      })()`,
      JSON.stringify({
        field: "pivot-source-1:field:1",
        item: "previous",
        items: ["(previous)", "(next)", "East", "West", "North"],
      }),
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
        const values = Object.fromEntries(
          (result?.cells ?? [])
            .filter((cell) => (
              cell.coordinates.measureId === 'pivot-source-1:measure:2'
              && cell.coordinates.column.length === 0
            ))
            .map((cell) => [
              cell.coordinates.row.map((member) => member.value).join('/')
                || 'Grand Total',
              plain(cell.value),
            ]),
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          workerUsed: (window.__pivotWorkerRequests ?? 0) > 0,
          measure: pivotTable?.definition.measures[1] ?? null,
          values,
        });
      })()`,
      JSON.stringify({
        busy: false,
        workerUsed: true,
        measure: {
          id: "pivot-source-1:measure:2",
          sourceFieldId: "pivot-source-1:field:2",
          caption: "Difference From Previous",
          summarizeBy: "sum",
          valueCalculation: {
            kind: "differenceFrom",
            baseFieldId: "pivot-source-1:field:1",
            baseItem: { kind: "previous" },
          },
        },
        values: {
          East: null,
          West: 10,
          North: -20,
          "Grand Total": null,
        },
      }),
    );

    await clickButtonByLabel(
      view,
      "Value Field Settings for Difference From Previous",
    );
    await waitForExpression(
      view,
      `(() => {
        const calculation = document.querySelector(
          '[data-testid="pivot-table-show-values-as"]',
        );
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        return JSON.stringify({
          calculation: calculation instanceof HTMLSelectElement
            ? calculation.value
            : null,
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          item: baseItem instanceof HTMLSelectElement
            ? baseItem.selectedOptions[0]?.text
            : null,
        });
      })()`,
      JSON.stringify({
        calculation: "differenceFrom",
        field: "Region",
        item: "(previous)",
      }),
    );
    await captureFailure(view, "pivot-difference-from-previous");

    await setTextInputByTestId(
      view,
      "pivot-table-measure-caption-input",
      "% Difference From Previous",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-show-values-as",
      "percentDifferenceFrom",
    );
    await waitForExpression(
      view,
      `(() => {
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        const format = document.querySelector(
          '[data-testid="pivot-table-measure-display-format-button"]',
        );
        return JSON.stringify({
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          item: baseItem instanceof HTMLSelectElement
            ? baseItem.selectedOptions[0]?.text
            : null,
          format: format?.textContent?.trim() ?? null,
        });
      })()`,
      JSON.stringify({
        field: "Region",
        item: "(previous)",
        format: "123Percent",
      }),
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
        const values = Object.fromEntries(
          (result?.cells ?? [])
            .filter((cell) => (
              cell.coordinates.measureId === 'pivot-source-1:measure:2'
              && cell.coordinates.column.length === 0
            ))
            .map((cell) => [
              cell.coordinates.row.map((member) => member.value).join('/')
                || 'Grand Total',
              rounded(cell.value),
            ]),
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          workerUsed: (window.__pivotWorkerRequests ?? 0) > 0,
          measure: pivotTable?.definition.measures[1] ?? null,
          values,
        });
      })()`,
      JSON.stringify({
        busy: false,
        workerUsed: true,
        measure: {
          id: "pivot-source-1:measure:2",
          sourceFieldId: "pivot-source-1:field:2",
          caption: "% Difference From Previous",
          summarizeBy: "sum",
          valueCalculation: {
            kind: "percentDifferenceFrom",
            baseFieldId: "pivot-source-1:field:1",
            baseItem: { kind: "previous" },
          },
          displayFormat: "0.00%",
        },
        values: {
          East: null,
          West: 0.5,
          North: -0.666667,
          "Grand Total": null,
        },
      }),
    );
    await clickButtonByLabel(
      view,
      "Value Field Settings for % Difference From Previous",
    );
    await waitForExpression(
      view,
      `(() => {
        const calculation = document.querySelector(
          '[data-testid="pivot-table-show-values-as"]',
        );
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        return JSON.stringify({
          calculation: calculation instanceof HTMLSelectElement
            ? calculation.value
            : null,
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          item: baseItem instanceof HTMLSelectElement
            ? baseItem.selectedOptions[0]?.text
            : null,
        });
      })()`,
      JSON.stringify({
        calculation: "percentDifferenceFrom",
        field: "Region",
        item: "(previous)",
      }),
    );
    await captureFailure(view, "pivot-percent-difference-from-previous");

    await setTextInputByTestId(
      view,
      "pivot-table-measure-caption-input",
      "Running Total",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-show-values-as",
      "runningTotal",
    );
    await waitForExpression(
      view,
      `(() => {
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        return JSON.stringify({
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          itemExists: baseItem !== null,
        });
      })()`,
      JSON.stringify({
        field: "Region",
        itemExists: false,
      }),
    );
    await view.click(
      '[data-testid="pivot-table-measure-display-format-button"]',
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="menuitemradio"]'))`,
      "true",
    );
    await view.evaluate(`(() => {
      const automatic = Array.from(
        document.querySelectorAll('[role="menuitemradio"]'),
      ).find((entry) => entry.textContent?.includes('Automatic'));
      if (!(automatic instanceof HTMLButtonElement)) {
        throw new Error('Missing Automatic number format');
      }
      automatic.click();
    })()`);
    await waitForExpression(
      view,
      `document.querySelector(
        '[data-testid="pivot-table-measure-display-format-button"]',
      )?.textContent?.trim() ?? null`,
      "123Automatic",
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
        const values = Object.fromEntries(
          (result?.cells ?? [])
            .filter((cell) => (
              cell.coordinates.measureId === 'pivot-source-1:measure:2'
              && cell.coordinates.column.length === 0
            ))
            .map((cell) => [
              cell.coordinates.row.map((member) => member.value).join('/')
                || 'Grand Total',
              plain(cell.value),
            ]),
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          workerUsed: (window.__pivotWorkerRequests ?? 0) > 0,
          measure: pivotTable?.definition.measures[1] ?? null,
          values,
        });
      })()`,
      JSON.stringify({
        busy: false,
        workerUsed: true,
        measure: {
          id: "pivot-source-1:measure:2",
          sourceFieldId: "pivot-source-1:field:2",
          caption: "Running Total",
          summarizeBy: "sum",
          valueCalculation: {
            kind: "runningTotal",
            baseFieldId: "pivot-source-1:field:1",
          },
        },
        values: {
          East: 20,
          West: 50,
          North: 60,
          "Grand Total": 60,
        },
      }),
    );
    await clickButtonByLabel(
      view,
      "Value Field Settings for Running Total",
    );
    await waitForExpression(
      view,
      `(() => {
        const calculation = document.querySelector(
          '[data-testid="pivot-table-show-values-as"]',
        );
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        return JSON.stringify({
          calculation: calculation instanceof HTMLSelectElement
            ? calculation.value
            : null,
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          itemExists: baseItem !== null,
        });
      })()`,
      JSON.stringify({
        calculation: "runningTotal",
        field: "Region",
        itemExists: false,
      }),
    );
    await captureFailure(view, "pivot-running-total");

    await setTextInputByTestId(
      view,
      "pivot-table-measure-caption-input",
      "% Running Total",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-show-values-as",
      "percentRunningTotal",
    );
    await waitForExpression(
      view,
      `(() => {
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        const format = document.querySelector(
          '[data-testid="pivot-table-measure-display-format-button"]',
        );
        return JSON.stringify({
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          itemExists: baseItem !== null,
          format: format?.textContent?.trim() ?? null,
        });
      })()`,
      JSON.stringify({
        field: "Region",
        itemExists: false,
        format: "123Percent",
      }),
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
        const values = Object.fromEntries(
          (result?.cells ?? [])
            .filter((cell) => (
              cell.coordinates.measureId === 'pivot-source-1:measure:2'
              && cell.coordinates.column.length === 0
            ))
            .map((cell) => [
              cell.coordinates.row.map((member) => member.value).join('/')
                || 'Grand Total',
              rounded(cell.value),
            ]),
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          workerUsed: (window.__pivotWorkerRequests ?? 0) > 0,
          measure: pivotTable?.definition.measures[1] ?? null,
          values,
        });
      })()`,
      JSON.stringify({
        busy: false,
        workerUsed: true,
        measure: {
          id: "pivot-source-1:measure:2",
          sourceFieldId: "pivot-source-1:field:2",
          caption: "% Running Total",
          summarizeBy: "sum",
          valueCalculation: {
            kind: "percentRunningTotal",
            baseFieldId: "pivot-source-1:field:1",
          },
          displayFormat: "0.00%",
        },
        values: {
          East: 0.333333,
          West: 0.833333,
          North: 1,
          "Grand Total": 1,
        },
      }),
    );
    await clickButtonByLabel(
      view,
      "Value Field Settings for % Running Total",
    );
    await waitForExpression(
      view,
      `(() => {
        const calculation = document.querySelector(
          '[data-testid="pivot-table-show-values-as"]',
        );
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        const format = document.querySelector(
          '[data-testid="pivot-table-measure-display-format-button"]',
        );
        return JSON.stringify({
          calculation: calculation instanceof HTMLSelectElement
            ? calculation.value
            : null,
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          itemExists: baseItem !== null,
          format: format?.textContent?.trim() ?? null,
        });
      })()`,
      JSON.stringify({
        calculation: "percentRunningTotal",
        field: "Region",
        itemExists: false,
        format: "123Percent",
      }),
    );
    await captureFailure(view, "pivot-percent-running-total");

    await setTextInputByTestId(
      view,
      "pivot-table-measure-caption-input",
      "Rank Smallest to Largest",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-show-values-as",
      "rankSmallestToLargest",
    );
    await waitForExpression(
      view,
      `(() => {
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        return JSON.stringify({
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          itemExists: baseItem !== null,
        });
      })()`,
      JSON.stringify({
        field: "Region",
        itemExists: false,
      }),
    );
    await view.click(
      '[data-testid="pivot-table-measure-display-format-button"]',
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="menuitemradio"]'))`,
      "true",
    );
    await view.evaluate(`(() => {
      const automatic = Array.from(
        document.querySelectorAll('[role="menuitemradio"]'),
      ).find((entry) => entry.textContent?.includes('Automatic'));
      if (!(automatic instanceof HTMLButtonElement)) {
        throw new Error('Missing Automatic number format');
      }
      automatic.click();
    })()`);
    await waitForExpression(
      view,
      `document.querySelector(
        '[data-testid="pivot-table-measure-display-format-button"]',
      )?.textContent?.trim() ?? null`,
      "123Automatic",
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
        const values = Object.fromEntries(
          (result?.cells ?? [])
            .filter((cell) => (
              cell.coordinates.measureId === 'pivot-source-1:measure:2'
              && cell.coordinates.column.length === 0
            ))
            .map((cell) => [
              cell.coordinates.row.map((member) => member.value).join('/')
                || 'Grand Total',
              plain(cell.value),
            ]),
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          workerUsed: (window.__pivotWorkerRequests ?? 0) > 0,
          measure: pivotTable?.definition.measures[1] ?? null,
          values,
        });
      })()`,
      JSON.stringify({
        busy: false,
        workerUsed: true,
        measure: {
          id: "pivot-source-1:measure:2",
          sourceFieldId: "pivot-source-1:field:2",
          caption: "Rank Smallest to Largest",
          summarizeBy: "sum",
          valueCalculation: {
            kind: "rankSmallestToLargest",
            baseFieldId: "pivot-source-1:field:1",
          },
        },
        values: {
          East: 2,
          West: 3,
          North: 1,
          "Grand Total": null,
        },
      }),
    );
    await clickButtonByLabel(
      view,
      "Value Field Settings for Rank Smallest to Largest",
    );
    await waitForExpression(
      view,
      `(() => {
        const calculation = document.querySelector(
          '[data-testid="pivot-table-show-values-as"]',
        );
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        const format = document.querySelector(
          '[data-testid="pivot-table-measure-display-format-button"]',
        );
        return JSON.stringify({
          calculation: calculation instanceof HTMLSelectElement
            ? calculation.value
            : null,
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          itemExists: baseItem !== null,
          format: format?.textContent?.trim() ?? null,
        });
      })()`,
      JSON.stringify({
        calculation: "rankSmallestToLargest",
        field: "Region",
        itemExists: false,
        format: "123Automatic",
      }),
    );
    await captureFailure(view, "pivot-rank-smallest-to-largest");

    await setTextInputByTestId(
      view,
      "pivot-table-measure-caption-input",
      "Rank Largest to Smallest",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-show-values-as",
      "rankLargestToSmallest",
    );
    await waitForExpression(
      view,
      `(() => {
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        return JSON.stringify({
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          itemExists: baseItem !== null,
        });
      })()`,
      JSON.stringify({
        field: "Region",
        itemExists: false,
      }),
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
        const values = Object.fromEntries(
          (result?.cells ?? [])
            .filter((cell) => (
              cell.coordinates.measureId === 'pivot-source-1:measure:2'
              && cell.coordinates.column.length === 0
            ))
            .map((cell) => [
              cell.coordinates.row.map((member) => member.value).join('/')
                || 'Grand Total',
              plain(cell.value),
            ]),
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          workerUsed: (window.__pivotWorkerRequests ?? 0) > 0,
          measure: pivotTable?.definition.measures[1] ?? null,
          values,
        });
      })()`,
      JSON.stringify({
        busy: false,
        workerUsed: true,
        measure: {
          id: "pivot-source-1:measure:2",
          sourceFieldId: "pivot-source-1:field:2",
          caption: "Rank Largest to Smallest",
          summarizeBy: "sum",
          valueCalculation: {
            kind: "rankLargestToSmallest",
            baseFieldId: "pivot-source-1:field:1",
          },
        },
        values: {
          East: 2,
          West: 1,
          North: 3,
          "Grand Total": null,
        },
      }),
    );
    await clickButtonByLabel(
      view,
      "Value Field Settings for Rank Largest to Smallest",
    );
    await waitForExpression(
      view,
      `(() => {
        const calculation = document.querySelector(
          '[data-testid="pivot-table-show-values-as"]',
        );
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        const format = document.querySelector(
          '[data-testid="pivot-table-measure-display-format-button"]',
        );
        return JSON.stringify({
          calculation: calculation instanceof HTMLSelectElement
            ? calculation.value
            : null,
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          itemExists: baseItem !== null,
          format: format?.textContent?.trim() ?? null,
        });
      })()`,
      JSON.stringify({
        calculation: "rankLargestToSmallest",
        field: "Region",
        itemExists: false,
        format: "123Automatic",
      }),
    );
    await captureFailure(view, "pivot-rank-largest-to-smallest");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-difference-from-previous-failure",
    );
    throw new Error(
      `Bun WebView PivotTable base-field calculation test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 40_000);

test("shows automatic PivotTable field subtotals in a real browser", async () => {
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
      ["West", "Miami", "30"],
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

    await view.click(
      '[data-testid="pivot-configure-pivot-source-1:field:1"]',
    );
    await setSelectValueByTestId(
      view,
      "pivot-subtotal-pivot-source-1:field:1",
      "automatic",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const select = document.querySelector(
          '[data-testid="pivot-subtotal-pivot-source-1:field:1"]',
        );
        const subtotalValue = pivotTable
          ? engine.getCellData(pivotTable.sheetId, 2, 2)?.value ?? null
          : null;
        return JSON.stringify({
          end: pivotTable
            ? engine.getPivotTableResultState(pivotTable.id)?.region.range.end
              ?? null
            : null,
          label: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 2, 0)?.value ?? null
            : null,
          mode: select instanceof HTMLSelectElement ? select.value : '',
          subtotals: pivotTable?.definition.subtotals ?? [],
          value: subtotalValue && typeof subtotalValue === 'object'
            && 'value' in subtotalValue
            ? Number(subtotalValue.value)
            : subtotalValue,
        });
      })()`,
      JSON.stringify({
        end: { row: 5, col: 2 },
        label: "East Total",
        mode: "automatic",
        subtotals: [{
          fieldId: "pivot-source-1:field:1",
          mode: "automatic",
        }],
        value: 20,
      }),
    );
    await captureFailure(view, "pivot-field-subtotals");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-field-subtotals-failure",
    );
    throw new Error(
      `Bun WebView PivotTable subtotal test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("groups PivotTable dates from the field panel in a real browser", async () => {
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
      ["Date", "Sales"],
      ["2024-01-05", "10"],
      ["2024-03-15", "20"],
      ["2025-01-10", "30"],
      ["2025-04-02", "40"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      runtime.getSpreadsheetRuntime().engine.formatCells(
        commands.getActiveSheet().id,
        [
          { row: 1, col: 0 },
          { row: 2, col: 0 },
          { row: 3, col: 0 },
          { row: 4, col: 0 },
        ],
        { displayFormat: 'yyyy-mm-dd' },
      );
    })()`);
    await setSelection(view, 0, 0, 4, 1);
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
    await view.click(
      '[data-testid="pivot-configure-pivot-source-1:field:1"]',
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-date-grouping-pivot-source-1:field:1"]'))`,
      "true",
    );

    await setSelectValueByTestId(
      view,
      "pivot-date-grouping-pivot-source-1:field:1",
      "yearsQuartersMonths",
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
        const select = document.querySelector(
          '[data-testid="pivot-date-grouping-pivot-source-1:field:1"]',
        );
        return JSON.stringify({
          grouping: pivotTable?.definition.dateGroupings ?? [],
          headers: state?.layout?.cells
            .filter((cell) => cell.role === 'rowFieldHeader')
            .map((cell) => cell.value) ?? [],
          mode: select instanceof HTMLSelectElement ? select.value : '',
          years: state?.result?.rowTree.map((year) => ({
            value: year.value,
            quarters: year.children.map((quarter) => quarter.value),
          })) ?? [],
        });
      })()`,
      JSON.stringify({
        grouping: [{
          fieldId: "pivot-source-1:field:1",
          levels: ["year", "quarter", "month"],
        }],
        headers: ["Years", "Quarters", "Months"],
        mode: "yearsQuartersMonths",
        years: [
          { value: "2024", quarters: ["Q1"] },
          { value: "2025", quarters: ["Q1", "Q2"] },
        ],
      }),
    );
    await captureFailure(view, "pivot-date-grouping");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-date-grouping-failure",
    );
    throw new Error(
      `Bun WebView PivotTable date-grouping test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("groups PivotTable numbers through the worker in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(() => {
      const nativePostMessage = Worker.prototype.postMessage;
      window.__pivotWorkerRequests = 0;
      Worker.prototype.postMessage = function (...args) {
        window.__pivotWorkerRequests += 1;
        return nativePostMessage.apply(this, args);
      };
    })()`);

    const rows = [
      ["Amount", "Sales"],
      ["-5", "10"],
      ["0", "20"],
      ["9.5", "30"],
      ["10", "40"],
      ["19.99", "50"],
      ["20", "60"],
      ["30", "70"],
      ["35", "80"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 8, 1);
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
      "pivot-add-pivot-source-1:field:1",
      "rows",
    );
    await view.click(
      '[data-testid="pivot-configure-pivot-source-1:field:1"]',
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-numeric-grouping-pivot-source-1:field:1"]'))`,
      "true",
    );
    await clickButtonByLabel(view, "Group numbers for Amount");
    await waitForExpression(
      view,
      `(() => {
        const dialog = document.querySelector(
          '[data-testid="pivot-table-numeric-grouping-dialog"]',
        );
        const start = document.querySelector(
          '[data-testid="pivot-table-numeric-grouping-start"]',
        );
        const end = document.querySelector(
          '[data-testid="pivot-table-numeric-grouping-end"]',
        );
        const step = document.querySelector(
          '[data-testid="pivot-table-numeric-grouping-step"]',
        );
        return JSON.stringify({
          open: dialog !== null,
          start: start instanceof HTMLInputElement ? start.value : null,
          end: end instanceof HTMLInputElement ? end.value : null,
          step: step instanceof HTMLInputElement ? step.value : null,
          focused: document.activeElement === start,
        });
      })()`,
      JSON.stringify({
        open: true,
        start: "-5",
        end: "35",
        step: "5",
        focused: true,
      }),
    );

    await setTextInputByTestId(
      view,
      "pivot-table-numeric-grouping-start",
      "0",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-numeric-grouping-end",
      "30",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-numeric-grouping-step",
      "10",
    );
    await view.click('[data-testid="pivot-table-numeric-grouping-apply"]');

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : null;
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        const button = document.querySelector(
          '[data-testid="pivot-numeric-grouping-pivot-source-1:field:1"]',
        );
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          workerUsed: (window.__pivotWorkerRequests ?? 0) > 0,
          grouping: pivotTable?.definition.numericGroupings ?? [],
          sourceField: state?.sourceFields?.at(-1) ?? null,
          headers: state?.layout?.cells
            .filter((cell) => cell.role === 'rowFieldHeader')
            .map((cell) => cell.value) ?? [],
          groups: state?.result?.rowTree.map((group) => group.value) ?? [],
          button: button?.textContent?.trim() ?? null,
        });
      })()`,
      JSON.stringify({
        busy: false,
        workerUsed: true,
        grouping: [{
          fieldId: "pivot-source-1:field:1",
          start: { kind: "number", value: 0 },
          end: { kind: "number", value: 30 },
          step: { kind: "number", value: 10 },
        }],
        sourceField: {
          id: "pivot-source-1:field:1:numeric-group",
          kind: "text",
          name: "Amount Groups",
          sourceColumn: 0,
          numericGrouping: {
            sourceFieldId: "pivot-source-1:field:1",
            start: { kind: "number", value: 0 },
            end: { kind: "number", value: 30 },
            step: { kind: "number", value: 10 },
          },
        },
        headers: ["Amount Groups"],
        groups: ["<0", "0–<10", "10–<20", "20–30", ">30"],
        button: "0 to 30 by 10",
      }),
    );
    await clickButtonByLabel(view, "Group numbers for Amount");
    await waitForExpression(
      view,
      `(() => {
        const start = document.querySelector(
          '[data-testid="pivot-table-numeric-grouping-start"]',
        );
        const end = document.querySelector(
          '[data-testid="pivot-table-numeric-grouping-end"]',
        );
        const step = document.querySelector(
          '[data-testid="pivot-table-numeric-grouping-step"]',
        );
        const clear = document.querySelector(
          '[data-testid="pivot-table-numeric-grouping-clear"]',
        );
        return JSON.stringify({
          start: start instanceof HTMLInputElement ? start.value : null,
          end: end instanceof HTMLInputElement ? end.value : null,
          step: step instanceof HTMLInputElement ? step.value : null,
          clearEnabled: clear instanceof HTMLButtonElement
            ? !clear.disabled
            : null,
        });
      })()`,
      JSON.stringify({
        start: "0",
        end: "30",
        step: "10",
        clearEnabled: true,
      }),
    );
    await captureFailure(view, "pivot-numeric-grouping");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-numeric-grouping-failure",
    );
    throw new Error(
      `Bun WebView PivotTable numeric-grouping test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("manually groups selected PivotTable items from the grid menu in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(() => {
      const nativePostMessage = Worker.prototype.postMessage;
      window.__pivotWorkerRequests = 0;
      Worker.prototype.postMessage = function (...args) {
        window.__pivotWorkerRequests += 1;
        return nativePostMessage.apply(this, args);
      };
    })()`);

    const rows = [
      ["Region", "Sales"],
      ["East", "10"],
      ["North", "20"],
      ["South", "30"],
      ["West", "40"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 4, 1);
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

    await setSelection(view, 1, 0, 2, 0);
    await rightClickCell(view, 1, 0);
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[data-testid="grid-context-menu-group-pivot-items"]',
      ))`,
      "true",
    );
    await view.click(
      '[data-testid="grid-context-menu-group-pivot-items"]',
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
          workerUsed: (window.__pivotWorkerRequests ?? 0) > 0,
          grouping: pivotTable?.definition.manualGroupings ?? [],
          groups: state?.result?.rowTree.map(
            (member) => member.displayValue,
          ) ?? [],
          firstValue: state?.layout?.cells.find((cell) => (
            cell.role === 'value'
            && cell.offset.row === 1
            && cell.offset.col === 1
          ))?.value ?? null,
        });
      })()`,
      JSON.stringify({
        workerUsed: true,
        grouping: [{
          fieldId: "pivot-source-1:field:1",
          fieldName: "Region Groups",
          groups: [{
            id: "pivot-source-1:field:1:manual-group:1",
            name: "Group1",
            items: ["East", "North"],
          }],
        }],
        groups: ["Group1", "South", "West"],
        firstValue: { kind: "number", value: 30 },
      }),
    );

    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const pivotTable = Object.values(engine.getPivotTables())[0];
      window.__manualGroupingMemberId = pivotTable
        ? engine.getPivotTableResultState(pivotTable.id)?.result?.rowTree[0]?.id
        : null;
    })()`);
    await view.click(
      '[data-testid="pivot-configure-pivot-source-1:field:1"]',
    );
    await clickButtonByLabel(view, "Manual group settings for Region");
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[data-testid="pivot-table-manual-grouping-dialog"]',
      ))`,
      "true",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-manual-grouping-field-name",
      "Territories",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-manual-grouping-group-name-pivot-source-1:field:1:manual-group:1",
      "Atlantic",
    );
    await captureFailure(view, "pivot-manual-group-settings");
    await view.click('[data-testid="pivot-table-manual-grouping-apply"]');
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
          grouping: pivotTable?.definition.manualGroupings ?? [],
          fieldHeader: state?.layout?.cells.find((cell) => (
            cell.role === 'rowFieldHeader'
          ))?.value ?? null,
          member: state?.result?.rowTree[0]?.displayValue ?? null,
          identityStable: state?.result?.rowTree[0]?.id
            === window.__manualGroupingMemberId,
        });
      })()`,
      JSON.stringify({
        grouping: [{
          fieldId: "pivot-source-1:field:1",
          fieldName: "Territories",
          groups: [{
            id: "pivot-source-1:field:1:manual-group:1",
            name: "Atlantic",
            items: ["East", "North"],
          }],
        }],
        fieldHeader: "Territories",
        member: "Atlantic",
        identityStable: true,
      }),
    );

    await setSelection(view, 1, 0, 1, 0);
    await rightClickCell(view, 1, 0);
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[data-testid="grid-context-menu-ungroup-pivot-items"]',
      ))`,
      "true",
    );
    await captureFailure(view, "pivot-manual-item-grouping");
    await view.click(
      '[data-testid="grid-context-menu-ungroup-pivot-items"]',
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
          grouping: pivotTable?.definition.manualGroupings ?? [],
          groups: state?.result?.rowTree.map(
            (member) => member.displayValue,
          ) ?? [],
        });
      })()`,
      JSON.stringify({
        grouping: [],
        groups: ["East", "North", "South", "West"],
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-manual-item-grouping-failure",
    );
    throw new Error(
      `Bun WebView PivotTable manual-grouping test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);
