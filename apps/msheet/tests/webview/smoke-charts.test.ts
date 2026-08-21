import { test } from "bun:test";
import { captureFailure, clickCell, ensureWebviewTmpDir, navigateEnglishSpreadsheet, pressKey, setCellInputFromStore, setSelection, waitForExpression, waitForGridLayoutReady } from "./harness";
import {
  beginPointerDragSheetObjectThroughHitTarget,
  clickButtonByLabel,
  clickByTestId,
  clickCheckboxByTestId,
  finishPointerDragSheetObject,
  pointerDragSheetObjectThroughHitTarget,
  setColorInputByTestId,
  setRangeInputByTestId,
  setSelectValueByTestId,
  setTextInputByTestId,
} from "./smoke-test-helpers";

test("inserts and manages chart sheet objects in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 0, "Month");
    await setCellInputFromStore(view, 0, 1, "Revenue");
    await setCellInputFromStore(view, 0, 2, "Cost");
    await setCellInputFromStore(view, 1, 0, "Jan");
    await setCellInputFromStore(view, 1, 1, "10");
    await setCellInputFromStore(view, 1, 2, "4");
    await setCellInputFromStore(view, 2, 0, "Feb");
    await setCellInputFromStore(view, 2, 1, "15");
    await setCellInputFromStore(view, 2, 2, "6");
    await setSelection(view, 0, 0, 2, 2);

    await clickButtonByLabel(view, "Insert chart");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="sheet-object-sheet-object-1"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-category-sheet-object-1-1"]')?.textContent?.trim() ?? ''`,
      "Feb",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-series-sheet-object-1-0"]')?.textContent?.trim() ?? ''`,
      "Revenue",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-bar-sheet-object-1-0-1"]')?.getAttribute('data-value') ?? ''`,
      "15",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('button[aria-label="Duplicate"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid^="sheet-object-resize-sheet-object-1-"]').length)`,
      "8",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        const object = data.sheetObjects?.['sheet-object-1'];
        return object
          ? JSON.stringify({
              count: Object.keys(data.sheetObjects ?? {}).length,
              source: object.chart?.source,
            })
          : '';
      })()`,
      JSON.stringify({
        count: 1,
        source: {
          kind: "range",
          sheetId: "sheet_1",
          range: {
            start: { row: 0, col: 0 },
            end: { row: 2, col: 2 },
          },
          orientation: "columns",
        },
      }),
    );
    await setCellInputFromStore(view, 2, 1, "24");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-bar-sheet-object-1-0-1"]')?.getAttribute('data-value') ?? ''`,
      "24",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-editor-panel"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const select = document.querySelector('[data-testid="chart-editor-source-kind-select"]');
        return select instanceof HTMLSelectElement ? select.value : '';
      })()`,
      "range",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-editor-data-style-options"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "column",
    );
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid^="chart-axis-tick-sheet-object-1-"]'))
        .map((entry) => entry.getAttribute('data-value'))
        .join(',')`,
      "0,5,10,15,20,25",
    );
    await waitForExpression(
      view,
      `(() => {
        const select = document.querySelector('[data-testid="chart-editor-type-select"]');
        return select instanceof HTMLSelectElement ? select.value : '';
      })()`,
      "column",
    );
    await setSelectValueByTestId(view, "chart-editor-type-select", "bar");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "bar",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-bar-sheet-object-1-0-1"]')?.getAttribute('data-value') ?? ''`,
      "24",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        return JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.type ?? '';
      })()`,
      "bar",
    );
    await setSelectValueByTestId(view, "chart-editor-type-select", "line");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "line",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-line-sheet-object-1-0"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-point-sheet-object-1-0-1"]')?.getAttribute('data-value') ?? ''`,
      "24",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        return JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.type ?? '';
      })()`,
      "line",
    );
    await setSelectValueByTestId(view, "chart-editor-type-select", "area");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "area",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-area-sheet-object-1-0"]'))`,
      "true",
    );
    await setSelectValueByTestId(view, "chart-editor-type-select", "pie");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "pie",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-slice-sheet-object-1-1"]')?.getAttribute('data-value') ?? ''`,
      "24",
    );
    await setSelectValueByTestId(view, "chart-editor-type-select", "doughnut");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "doughnut",
    );
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="chart-slice-sheet-object-1-0"]')?.getAttribute('d')?.includes('A 0.58 0.58'))`,
      "true",
    );
    await setSelectValueByTestId(view, "chart-editor-type-select", "scatter");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "scatter",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-point-sheet-object-1-0-1"]')?.getAttribute('data-x-value') ?? ''`,
      "2",
    );
    // Scatter charts support independent primary/secondary numeric axes and straight lines.
    await clickByTestId(view, "chart-editor-series-toggle-1");
    await waitForExpression(
      view,
      `(() => {
        const type = document.querySelector('[data-testid="chart-editor-series-type-1"]');
        const axis = document.querySelector('[data-testid="chart-editor-series-axis-1"]');
        return JSON.stringify({
          typeDisabled: type instanceof HTMLSelectElement ? type.disabled : null,
          axisDisabled: axis instanceof HTMLSelectElement ? axis.disabled : null,
        });
      })()`,
      JSON.stringify({ typeDisabled: true, axisDisabled: false }),
    );
    await setTextInputByTestId(view, "chart-editor-series-line-width-1", "3");
    await setSelectValueByTestId(view, "chart-editor-series-axis-1", "secondary");
    await waitForExpression(
      view,
      `(() => {
        const render = document.querySelector('[data-testid="chart-render-sheet-object-1"]');
        const primaryX = document.querySelector('[data-testid="chart-primary-x-value-axis-sheet-object-1"]');
        const secondaryX = document.querySelector('[data-testid="chart-secondary-x-value-axis-sheet-object-1"]');
        const line = document.querySelector('[data-testid="chart-scatter-line-sheet-object-1-1"]');
        const path = line?.querySelector('path');
        return JSON.stringify({
          kind: render?.getAttribute('data-chart-kind'),
          base: render?.getAttribute('data-chart-base-kind'),
          primaryX: !!primaryX,
          secondaryX: !!secondaryX,
          axis: line?.getAttribute('data-axis-group'),
          width: path?.getAttribute('stroke-width'),
        });
      })()`,
      JSON.stringify({
        kind: "combo",
        base: "scatter",
        primaryX: true,
        secondaryX: true,
        axis: "secondary",
        width: "3",
      }),
    );
    await setSelectValueByTestId(view, "chart-editor-series-axis-1", "primary");
    await view.evaluate(`(() => {
      const button = document.querySelector(
        '[data-testid="chart-editor-series-style-reset-1"]',
      );
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error("Missing scatter series style reset");
      }
      button.click();
    })()`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "scatter",
    );
    await view.evaluate(`(() => {
      const button = document.querySelector('[data-testid="chart-editor-series-toggle-1"]');
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error("Missing scatter series toggle");
      }
      button.click();
    })()`);
    await setSelectValueByTestId(view, "chart-editor-type-select", "bar");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "bar",
    );
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="chart-editor-title-input"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "Chart 1",
    );
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="chart-editor-source-range-input"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "A1:C3",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid^="chart-editor-series-row-"]').length)`,
      "2",
    );
    await clickButtonByLabel(view, "Cost color");
    await waitForExpression(
      view,
      `String(!!document.querySelector('button[aria-label="Use Cost color #ea4335"]'))`,
      "true",
    );
    await view.click('button[aria-label="Use Cost color #ea4335"]');
    await waitForExpression(
      view,
      `getComputedStyle(document.querySelector('[data-testid="chart-bar-sheet-object-1-1-0"]')).backgroundColor`,
      "rgb(234, 67, 53)",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        return JSON.stringify(JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.series ?? null);
      })()`,
      JSON.stringify([
        { color: "#4285f4", sourceIndex: 0 },
        { color: "#ea4335", sourceIndex: 1 },
      ]),
    );
    await setCellInputFromStore(view, 1, 3, "North");
    await setCellInputFromStore(view, 2, 3, "South");
    await setCellInputFromStore(view, 0, 4, "Forecast");
    await setCellInputFromStore(view, 1, 4, "12");
    await setCellInputFromStore(view, 2, 4, "18");
    // Rename a series in place: applies immediately on Enter.
    await clickByTestId(view, "chart-editor-series-toggle-1");
    await setTextInputByTestId(view, "chart-editor-series-name-1", "Expenses");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        return JSON.stringify(JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.series ?? null);
      })()`,
      JSON.stringify([
        { color: "#4285f4", sourceIndex: 0 },
        { color: "#ea4335", name: "Expenses", sourceIndex: 1 },
      ]),
    );

    // Per-series type and axis choices render as a real combo chart.
    await setSelectValueByTestId(view, "chart-editor-type-select", "column");
    await setSelectValueByTestId(view, "chart-editor-series-type-1", "line");
    await setSelectValueByTestId(view, "chart-editor-series-axis-1", "secondary");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "combo",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-line-sheet-object-1-1"]')?.getAttribute('data-axis-group') ?? ''`,
      "secondary",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-secondary-value-axis-sheet-object-1"]'))`,
      "true",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector(
        '[data-testid="chart-editor-secondary-category-axis-toggle"]',
      );
      if (!(input instanceof HTMLInputElement)) {
        throw new Error("Missing secondary category axis toggle");
      }
      input.click();
    })()`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-secondary-category-axis-sheet-object-1"]')?.getAttribute('data-axis-position') ?? ''`,
      "top",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-secondary-category-sheet-object-1-0"]')?.textContent?.trim() ?? ''`,
      "Jan",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector(
        '[data-testid="chart-editor-secondary-category-axis-toggle"]',
      );
      if (input instanceof HTMLInputElement) input.click();
    })()`);
    await setSelectValueByTestId(view, "chart-editor-series-type-1", "scatter");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-scatter-sheet-object-1-1"]')?.getAttribute('data-axis-group') ?? ''`,
      "secondary",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-secondary-x-value-axis-sheet-object-1"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-point-sheet-object-1-1-0"]')?.getAttribute('data-x-value') ?? ''`,
      "1",
    );
    await setSelectValueByTestId(view, "chart-editor-series-type-1", "line");
    await setSelectValueByTestId(view, "chart-editor-type-select", "bar");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "combo",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-combo-orientation') ?? ''`,
      "horizontal",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-line-sheet-object-1-1"]')?.getAttribute('data-axis-group') ?? ''`,
      "secondary",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-secondary-value-axis-sheet-object-1"]')?.getAttribute('data-axis-position') ?? ''`,
      "top",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-category-axis-sheet-object-1"]')?.getAttribute('data-axis-position') ?? ''`,
      "left",
    );
    await view.evaluate(`(() => {
      const details = document.querySelector('[data-testid="chart-editor-axis-options"]');
      if (!(details instanceof HTMLDetailsElement)) {
        throw new Error("Missing chart axis options");
      }
      details.open = true;
    })()`);
    await setTextInputByTestId(view, "chart-editor-axis-minimum", "1");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.axes?.primaryValue?.minimum ?? '')`,
      "1",
    );
    await setTextInputByTestId(view, "chart-editor-axis-maximum", "100");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.axes?.primaryValue?.maximum ?? '')`,
      "100",
    );
    await setTextInputByTestId(view, "chart-editor-axis-number-format", "$0.0");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.axes?.primaryValue?.numberFormat ?? '')`,
      "$0.0",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="chart-editor-axis-logarithmic"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error("Missing primary logarithmic-axis toggle");
      }
      input.click();
    })()`);
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.axes?.primaryValue?.logarithmic ?? '')`,
      "true",
    );
    await setTextInputByTestId(view, "chart-editor-axis-log-base", "10");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.axes?.primaryValue?.logBase ?? '')`,
      "10",
    );
    await setSelectValueByTestId(view, "chart-editor-axis-crossing-mode", "custom");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-editor-axis-crossing-value"]'))`,
      "true",
    );
    await setTextInputByTestId(view, "chart-editor-axis-crossing-value", "5");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.axes?.primaryValue?.crossesAt ?? '')`,
      "5",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-axis-crossing-sheet-object-1"]')?.getAttribute('data-axis-scale') ?? ''`,
      "logarithmic",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-axis-crossing-sheet-object-1"]')?.getAttribute('data-crossing-value') ?? ''`,
      "5",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-value-label-sheet-object-1-0"]')?.textContent?.trim() ?? ''`,
      "$1.0",
    );
    await setSelectValueByTestId(view, "chart-editor-series-axis-1", "primary");
    await setSelectValueByTestId(view, "chart-editor-series-type-1", "");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "bar",
    );

    // Reorder applies immediately.
    await clickByTestId(view, "chart-editor-series-up-1");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        return JSON.stringify(JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.series ?? null);
      })()`,
      JSON.stringify([
        { color: "#ea4335", name: "Expenses", sourceIndex: 1 },
        { color: "#4285f4", sourceIndex: 0 },
      ]),
    );

    // Pick X-axis labels from the grid; the range applies only after Done.
    await clickByTestId(view, "chart-editor-category-pick");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-editor-category-range-input"]')?.getAttribute('data-picking') ?? ''`,
      "true",
    );
    await setSelection(view, 1, 3, 2, 3);
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="chart-editor-category-range-input"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "D2:D3",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-category-sheet-object-1-0"]')?.textContent?.trim() ?? ''`,
      "Jan",
    );
    await clickByTestId(view, "chart-editor-category-range-input-done");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';
        const chart = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart;
        return JSON.stringify(chart?.categorySource ?? null);
      })()`,
      JSON.stringify({
        range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
        sheetId: "sheet_1",
      }),
    );

    // Add a series: values picking arms automatically and applies on release.
    await clickByTestId(view, "chart-editor-series-add");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-editor-series-row-new"]'))`,
      "true",
    );
    await setSelection(view, 1, 4, 2, 4);
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="chart-editor-series-values-new"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "E2:E3",
    );
    await clickByTestId(view, "chart-editor-series-values-new-done");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-editor-series-row-new"]'))`,
      "false",
    );

    // Link the new series name to a cell.
    await clickByTestId(view, "chart-editor-series-name-pick-2");
    await setSelection(view, 0, 4, 0, 4);
    await clickByTestId(view, "chart-editor-series-name-2-done");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';
        const chart = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart;
        return JSON.stringify({ categorySource: chart?.categorySource, series: chart?.series });
      })()`,
      JSON.stringify({
        categorySource: {
          range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
          sheetId: "sheet_1",
        },
        series: [
          { color: "#ea4335", name: "Expenses", sourceIndex: 1 },
          { color: "#4285f4", sourceIndex: 0 },
          {
            color: "#fbbc04",
            nameSource: { cell: { row: 0, col: 4 }, sheetId: "sheet_1" },
            valuesSource: {
              range: { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
              sheetId: "sheet_1",
            },
          },
        ],
      }),
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-category-sheet-object-1-0"]')?.textContent?.trim() ?? ''`,
      "North",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-series-sheet-object-1-0"]')?.textContent?.trim() ?? ''`,
      "Expenses",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-series-sheet-object-1-2"]')?.textContent?.trim() ?? ''`,
      "Forecast",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-bar-sheet-object-1-2-1"]')?.getAttribute('data-value') ?? ''`,
      "18",
    );

    // The data range is edited directly in the panel: invalid text errors inline,
    // valid text applies on Enter.
    await setTextInputByTestId(view, "chart-editor-source-range-input", "A1; B1");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-editor-source-range-input"]')?.getAttribute('aria-invalid') ?? ''`,
      "true",
    );
    await setTextInputByTestId(view, "chart-editor-source-range-input", "A1:B3");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="chart-editor-source-range-input"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "A1:B3",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-bar-sheet-object-1-1-0"]'))`,
      "false",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const source = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.source;
        return source ? JSON.stringify(source.range) : '';
      })()`,
      JSON.stringify({
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      }),
    );

    await clickButtonByLabel(view, "Plot rows as series");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-category-sheet-object-1-0"]')?.textContent ?? ''`,
      "Revenue",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-series-sheet-object-1-0"]')?.textContent?.trim() ?? ''`,
      "Jan",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-bar-sheet-object-1-1-0"]')?.getAttribute('data-value') ?? ''`,
      "24",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        return JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.source?.orientation ?? '';
      })()`,
      "rows",
    );

    // Arm source picking, preview a grid selection, then cancel with Escape.
    await clickByTestId(view, "chart-editor-source-pick");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-editor-source-range-input"]')?.getAttribute('data-picking') ?? ''`,
      "true",
    );
    await view.evaluate(`new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(resolve)))`);
    await setSelection(view, 0, 0, 1, 2);
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="chart-editor-source-range-input"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "A1:C2",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-category-sheet-object-1-1"]'))`,
      "false",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const source = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.source;
        return source ? JSON.stringify(source.range) : '';
      })()`,
      JSON.stringify({
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      }),
    );
    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="chart-editor-source-range-input"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "A1:B3",
    );

    // Pick again and apply explicitly with Done.
    await clickByTestId(view, "chart-editor-source-pick");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-editor-source-range-input"]')?.getAttribute('data-picking') ?? ''`,
      "true",
    );
    await view.evaluate(`new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(resolve)))`);
    await setSelection(view, 0, 0, 1, 2);
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="chart-editor-source-range-input"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "A1:C2",
    );
    await clickByTestId(view, "chart-editor-source-range-input-done");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-category-sheet-object-1-1"]')?.textContent ?? ''`,
      "Cost",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-bar-sheet-object-1-0-1"]')?.getAttribute('data-value') ?? ''`,
      "4",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const source = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.source;
        return source ? JSON.stringify(source.range) : '';
      })()`,
      JSON.stringify({
        start: { row: 0, col: 0 },
        end: { row: 1, col: 2 },
      }),
    );

    await setTextInputByTestId(view, "chart-editor-title-input", "Sales Mix");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-title-sheet-object-1"]')?.textContent?.trim() ?? ''`,
      "Sales Mix",
    );
    await setCellInputFromStore(
      view,
      1,
      0,
      "January actual revenue with a deliberately long name",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-series-sheet-object-1-0"]')?.getAttribute('title') ?? ''`,
      "January actual revenue with a deliberately long name",
    );

    // A non-overlay legend reserves plot space on its configured side.
    await waitForExpression(
      view,
      `(() => {
        const layout = document.querySelector('[data-testid="chart-legend-layout-sheet-object-1"]');
        const plot = document.querySelector('[data-testid="chart-plot-layout-sheet-object-1"]');
        const legend = document.querySelector('[data-testid="chart-legend-sheet-object-1"]');
        if (!(layout instanceof HTMLElement)
          || !(plot instanceof HTMLElement)
          || !(legend instanceof HTMLElement)) return 'false';
        const layoutRect = layout.getBoundingClientRect();
        const plotRect = plot.getBoundingClientRect();
        const legendRect = legend.getBoundingClientRect();
        return String(
          layout.getAttribute('data-legend-position') === 'right'
          && layout.getAttribute('data-legend-overlay') === 'false'
          && layoutRect.width - plotRect.width >= 60
          && Math.abs(plotRect.right - legendRect.left) <= 2
        );
      })()`,
      "true",
    );
    await view.evaluate(`(() => {
      const details = document.querySelector('[data-testid="chart-editor-legend-label-options"]');
      if (!(details instanceof HTMLDetailsElement)) {
        throw new Error("Missing legend options");
      }
      details.open = true;
    })()`);
    await setSelectValueByTestId(view, "chart-editor-legend-position", "left");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';
        return JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.legend?.position ?? '';
      })()`,
      "left",
    );
    await waitForExpression(
      view,
      `(() => {
        const plot = document.querySelector('[data-testid="chart-plot-layout-sheet-object-1"]');
        const legend = document.querySelector('[data-testid="chart-legend-sheet-object-1"]');
        if (!(plot instanceof HTMLElement) || !(legend instanceof HTMLElement)) return 'false';
        return String(legend.getBoundingClientRect().right <= plot.getBoundingClientRect().left + 2);
      })()`,
      "true",
    );

    // Overlay mode restores the full plot area and places the legend over it.
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="chart-editor-legend-overlay"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error("Missing chart editor legend overlay toggle");
      }
      input.click();
    })()`);
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.legend?.overlay ?? false)`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const layout = document.querySelector('[data-testid="chart-legend-layout-sheet-object-1"]');
        const plot = document.querySelector('[data-testid="chart-plot-layout-sheet-object-1"]');
        const legend = document.querySelector('[data-testid="chart-legend-sheet-object-1"]');
        if (!(layout instanceof HTMLElement)
          || !(plot instanceof HTMLElement)
          || !(legend instanceof HTMLElement)) return 'false';
        const layoutRect = layout.getBoundingClientRect();
        const plotRect = plot.getBoundingClientRect();
        const legendRect = legend.getBoundingClientRect();
        return String(
          Math.abs(layoutRect.width - plotRect.width) <= 2
          && legendRect.left >= layoutRect.left
          && legendRect.right <= layoutRect.right
        );
      })()`,
      "true",
    );
    await setSelectValueByTestId(view, "chart-editor-legend-position", "topRight");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-legend-sheet-object-1"]')?.getAttribute('data-position') ?? ''`,
      "topRight",
    );
    await waitForExpression(
      view,
      `(() => {
        const plot = document.querySelector('[data-testid="chart-plot-layout-sheet-object-1"]');
        const legend = document.querySelector('[data-testid="chart-legend-sheet-object-1"]');
        if (!(plot instanceof HTMLElement) || !(legend instanceof HTMLElement)) return 'false';
        const plotRect = plot.getBoundingClientRect();
        const legendRect = legend.getBoundingClientRect();
        const label = legend.querySelector('[data-testid="chart-series-sheet-object-1-0"] span:last-child');
        return String(
          legendRect.top >= plotRect.top
          && legendRect.top <= plotRect.top + 8
          && legendRect.right <= plotRect.right
          && label instanceof HTMLElement
          && label.scrollWidth > label.clientWidth
        );
      })()`,
      "true",
    );

    // Per-series fill, line, and marker styling stays durable across chart types.
    await clickByTestId(view, "chart-editor-series-toggle-0");
    await clickButtonByLabel(
      view,
      "January actual revenue with a deliberately long name fill color",
    );
    await setColorInputByTestId(view, "chart-series-fill-color-more-input-0", "#ff8800");
    await setRangeInputByTestId(view, "chart-editor-series-fill-transparency-0", "35");
    await waitForExpression(
      view,
      `JSON.stringify({
        type: document.querySelector('[data-testid="chart-editor-series-fill-transparency-0"]')?.getAttribute('type'),
        value: document.querySelector('[data-testid="chart-editor-series-fill-transparency-0-value"]')?.textContent,
        transparency: JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.series?.[0]?.style?.fill?.transparency,
      })`,
      JSON.stringify({ type: "range", value: "35%", transparency: 0.35 }),
    );
    await clickButtonByLabel(
      view,
      "January actual revenue with a deliberately long name line color",
    );
    await setColorInputByTestId(view, "chart-series-line-color-more-input-0", "#7c3aed");
    await setTextInputByTestId(view, "chart-editor-series-line-width-0", "4");
    await setSelectValueByTestId(view, "chart-editor-series-line-dash-0", "dashDot");
    await setRangeInputByTestId(view, "chart-editor-series-line-transparency-0", "25");
    await setSelectValueByTestId(view, "chart-editor-series-marker-shape-0", "diamond");
    await setTextInputByTestId(view, "chart-editor-series-marker-size-0", "14");
    await clickButtonByLabel(
      view,
      "January actual revenue with a deliberately long name marker fill color",
    );
    await setColorInputByTestId(
      view,
      "chart-series-marker-fill-color-more-input-0",
      "#fbbc04",
    );
    await clickButtonByLabel(
      view,
      "January actual revenue with a deliberately long name marker outline color",
    );
    await setColorInputByTestId(
      view,
      "chart-series-marker-line-color-more-input-0",
      "#111827",
    );
    await waitForExpression(
      view,
      `JSON.stringify(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.series?.[0]?.style ?? {})`,
      JSON.stringify({
        fill: { color: "#ff8800", transparency: 0.35 },
        line: {
          color: "#7c3aed",
          dash: "dashDot",
          transparency: 0.25,
          width: 4,
        },
        marker: {
          fill: { color: "#fbbc04" },
          line: { color: "#111827" },
          shape: "diamond",
          size: 14,
        },
      }),
    );
    await waitForExpression(
      view,
      `(() => {
        const bar = document.querySelector('[data-testid="chart-bar-sheet-object-1-0-0"]');
        if (!(bar instanceof HTMLElement)) return 'false';
        const style = getComputedStyle(bar);
        return String(
          style.backgroundColor === 'rgba(255, 136, 0, 0.65)'
          && style.opacity === '1'
          && style.borderColor === 'rgba(124, 58, 237, 0.75)'
        );
      })()`,
      "true",
    );
    await setSelectValueByTestId(view, "chart-editor-type-select", "line");
    await waitForExpression(
      view,
      `(() => {
        const line = document.querySelector('[data-testid="chart-line-sheet-object-1-0"] path');
        const marker = document.querySelector('[data-testid="chart-point-sheet-object-1-0-0"]');
        if (!line || !marker) return 'false';
        return String(
          line.getAttribute('stroke') === '#7c3aed'
          && line.getAttribute('stroke-width') === '4'
          && line.getAttribute('stroke-dasharray') === '16 8 4 8'
          && line.getAttribute('stroke-opacity') === '0.75'
          && marker.getAttribute('data-marker-shape') === 'diamond'
          && marker.getAttribute('data-marker-size') === '14'
          && marker.getAttribute('data-marker-fill') === '#fbbc04'
          && marker.getAttribute('data-marker-line') === '#111827'
        );
      })()`,
      "true",
    );
    await setSelectValueByTestId(view, "chart-editor-type-select", "bar");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "bar",
    );

    // Data-label content, formatting, and positioning stay durable and render mechanically.
    await clickCheckboxByTestId(view, "chart-editor-data-labels-toggle");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabels ?? false)`,
      "true",
    );
    await clickCheckboxByTestId(view, "chart-editor-label-category");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.showCategoryName ?? false)`,
      "true",
    );
    await clickCheckboxByTestId(view, "chart-editor-label-series");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.showSeriesName ?? false)`,
      "true",
    );
    await clickCheckboxByTestId(view, "chart-editor-label-legend-key");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.showLegendKey ?? false)`,
      "true",
    );
    await setSelectValueByTestId(view, "chart-editor-label-position", "insideEnd");
    await waitForExpression(
      view,
      `JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.position ?? ''`,
      "insideEnd",
    );
    await setTextInputByTestId(view, "chart-editor-label-separator", "\\n");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `JSON.stringify(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.separator ?? '')`,
      JSON.stringify("\n"),
    );
    await setTextInputByTestId(view, "chart-editor-label-number-format", "$0.0");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.numberFormat ?? ''`,
      "$0.0",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-data-label-sheet-object-1-0-0"]')?.getAttribute('data-label-text') ?? ''`,
      "January actual revenue with a deliberately long name\nRevenue\n$10.0",
    );
    await waitForExpression(
      view,
      `(() => {
        const label = document.querySelector('[data-testid="chart-data-label-sheet-object-1-0-0"]');
        if (!(label instanceof HTMLElement)) return 'false';
        return String(
          label.getAttribute('data-position') === 'insideEnd'
          && label.style.transform === 'translate(-100%, -50%)'
          && !!label.querySelector('[data-testid="chart-data-label-sheet-object-1-0-0-legend-key"]')
        );
      })()`,
      "true",
    );

    // Pie percentages use the same content model and expose callout leader geometry.
    await setSelectValueByTestId(view, "chart-editor-type-select", "pie");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "pie",
    );
    await clickCheckboxByTestId(view, "chart-editor-label-value");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.showValue ?? true)`,
      "false",
    );
    await clickCheckboxByTestId(view, "chart-editor-label-series");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.showSeriesName ?? true)`,
      "false",
    );
    await clickCheckboxByTestId(view, "chart-editor-label-percentage");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.showPercentage ?? false)`,
      "true",
    );
    await setSelectValueByTestId(view, "chart-editor-label-position", "callout");
    await waitForExpression(
      view,
      `JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.position ?? ''`,
      "callout",
    );
    await setTextInputByTestId(view, "chart-editor-label-separator", " · ");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.separator ?? ''`,
      " · ",
    );
    await setTextInputByTestId(view, "chart-editor-label-number-format", "0.0%");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-data-label-sheet-object-1-0-0"]')?.getAttribute('data-label-text') ?? ''`,
      "Revenue · 71.4%",
    );
    await waitForExpression(
      view,
      `(() => {
        const chart = document.querySelector('[data-testid="chart-render-sheet-object-1"]');
        const label = document.querySelector('[data-testid="chart-data-label-sheet-object-1-0-0"]');
        const leader = document.querySelector('[data-testid="chart-data-label-leader-sheet-object-1-0-0"]');
        if (!(chart instanceof HTMLElement) || !(label instanceof HTMLElement) || !leader) {
          return 'false';
        }
        const chartRect = chart.getBoundingClientRect();
        const labelRect = label.getBoundingClientRect();
        return String(
          label.getAttribute('data-position') === 'callout'
          && labelRect.left >= chartRect.left
          && labelRect.right <= chartRect.right
          && labelRect.top >= chartRect.top
          && labelRect.bottom <= chartRect.bottom
        );
      })()`,
      "true",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="chart-editor-legend-toggle"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error("Missing chart editor legend toggle");
      }

      input.click();
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-series-sheet-object-1-0"]'))`,
      "false",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const chart = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart;
        return JSON.stringify({
          showLegend: chart?.showLegend,
          title: chart?.title,
        });
      })()`,
      JSON.stringify({
        showLegend: false,
        title: "Sales Mix",
      }),
    );

    await clickCell(view, 14, 8);
    await waitForExpression(
      view,
      `String(!!document.querySelector('button[aria-label="Duplicate"]'))`,
      "false",
    );
    await pointerDragSheetObjectThroughHitTarget(view, "sheet-object-sheet-object-1");
    await waitForExpression(
      view,
      `String(!!document.querySelector('button[aria-label="Duplicate"]'))`,
      "true",
    );

    await beginPointerDragSheetObjectThroughHitTarget(view, "sheet-object-sheet-object-1", {
      deltaX: 40,
      deltaY: 30,
    });
    await waitForExpression(
      view,
      `(() => {
        const drag = window.__msheetSheetObjectDrag;
        if (!drag) return '';
        const object = document.querySelector('[data-testid="sheet-object-sheet-object-1"]');
        if (!(object instanceof HTMLElement)) return '';

        const rect = object.getBoundingClientRect();
        return String(Math.round(rect.left - drag.previewRect.left))
          + ','
          + String(Math.round(rect.top - drag.previewRect.top));
      })()`,
      "40,30",
    );
    await finishPointerDragSheetObject(view);
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const anchor = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.anchor;
        return anchor
          ? \`\${anchor.cell.row},\${anchor.cell.col},\${anchor.offsetX},\${anchor.offsetY}\`
          : '';
      })()`,
      "2,4,-44,-6",
    );

    await beginPointerDragSheetObjectThroughHitTarget(view, "sheet-object-resize-sheet-object-1-se", {
      deltaX: 30,
      deltaY: 20,
      offsetX: 3,
      offsetY: 3,
      previewTestId: "sheet-object-sheet-object-1",
    });
    await waitForExpression(
      view,
      `(() => {
        const drag = window.__msheetSheetObjectDrag;
        if (!drag) return '';
        const object = document.querySelector('[data-testid="sheet-object-sheet-object-1"]');
        if (!(object instanceof HTMLElement)) return '';

        const rect = object.getBoundingClientRect();
        return String(Math.round(rect.width - drag.previewRect.width))
          + ','
          + String(Math.round(rect.height - drag.previewRect.height));
      })()`,
      "30,20",
    );
    await finishPointerDragSheetObject(view);
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const anchor = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.anchor;
        return anchor
          ? \`\${anchor.offsetX},\${anchor.offsetY},\${anchor.width},\${anchor.height}\`
          : '';
      })()`,
      "-44,-6,390,260",
    );

    await beginPointerDragSheetObjectThroughHitTarget(view, "sheet-object-resize-sheet-object-1-nw", {
      deltaX: 20,
      deltaY: 10,
      offsetX: 3,
      offsetY: 3,
      previewTestId: "sheet-object-sheet-object-1",
    });
    await waitForExpression(
      view,
      `(() => {
        const drag = window.__msheetSheetObjectDrag;
        if (!drag) return '';
        const object = document.querySelector('[data-testid="sheet-object-sheet-object-1"]');
        if (!(object instanceof HTMLElement)) return '';

        const rect = object.getBoundingClientRect();
        return String(Math.round(rect.left - drag.previewRect.left))
          + ','
          + String(Math.round(rect.top - drag.previewRect.top))
          + ','
          + String(Math.round(rect.width - drag.previewRect.width))
          + ','
          + String(Math.round(rect.height - drag.previewRect.height));
      })()`,
      "20,10,-20,-10",
    );
    await finishPointerDragSheetObject(view);
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const anchor = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.anchor;
        return anchor
          ? \`\${anchor.cell.row},\${anchor.cell.col},\${anchor.offsetX},\${anchor.offsetY},\${anchor.width},\${anchor.height}\`
          : '';
      })()`,
      "2,4,-24,4,370,250",
    );

    await beginPointerDragSheetObjectThroughHitTarget(view, "sheet-object-sheet-object-1", {
      deltaX: -50,
      deltaY: -40,
    });
    await waitForExpression(
      view,
      `(() => {
        const drag = window.__msheetSheetObjectDrag;
        if (!drag) return '';
        const object = document.querySelector('[data-testid="sheet-object-sheet-object-1"]');
        if (!(object instanceof HTMLElement)) return '';

        const rect = object.getBoundingClientRect();
        return String(Math.round(rect.left - drag.previewRect.left))
          + ','
          + String(Math.round(rect.top - drag.previewRect.top));
      })()`,
      "-50,-40",
    );
    await finishPointerDragSheetObject(view);
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const anchor = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.anchor;
        return anchor
          ? \`\${anchor.cell.row},\${anchor.cell.col},\${anchor.offsetX},\${anchor.offsetY},\${anchor.width},\${anchor.height}\`
          : '';
      })()`,
      "0,3,26,12,370,250",
    );

    await clickButtonByLabel(view, "Duplicate");
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid^="sheet-object-sheet-object-"]').length)`,
      "2",
    );
    await clickButtonByLabel(view, "Delete");
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid^="sheet-object-sheet-object-"]').length)`,
      "1",
    );

    await pointerDragSheetObjectThroughHitTarget(view, "sheet-object-sheet-object-1");
    await clickButtonByLabel(view, "Delete");
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid^="sheet-object-sheet-object-"]').length)`,
      "0",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        return String(Object.keys(data.sheetObjects ?? {}).length);
      })()`,
      "0",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-chart-objects-failure");
    throw new Error(
      `Bun WebView chart objects test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 35_000);

test("creates and live-updates a bubble chart in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1200,
    height: 800,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 0, "X");
    await setCellInputFromStore(view, 0, 1, "Y");
    await setCellInputFromStore(view, 0, 2, "Size");
    await setCellInputFromStore(view, 1, 0, "1");
    await setCellInputFromStore(view, 1, 1, "10");
    await setCellInputFromStore(view, 1, 2, "100");
    await setCellInputFromStore(view, 2, 0, "2");
    await setCellInputFromStore(view, 2, 1, "20");
    await setCellInputFromStore(view, 2, 2, "25");
    await setCellInputFromStore(view, 3, 0, "3");
    await setCellInputFromStore(view, 3, 1, "30");
    await setCellInputFromStore(view, 3, 2, "0");
    await setSelection(view, 0, 0, 3, 1);

    await clickButtonByLabel(view, "Insert chart");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-editor-panel"]'))`,
      "true",
    );
    await clickByTestId(view, "chart-editor-series-toggle-0");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-editor-series-bubble-sizes-0"]'))`,
      "false",
    );
    await setSelectValueByTestId(view, "chart-editor-type-select", "bubble");
    await waitForExpression(
      view,
      `(() => {
        const axis = document.querySelector('[data-testid="chart-editor-series-axis-0"]');
        const sizes = document.querySelector('[data-testid="chart-editor-series-bubble-sizes-0"]');
        return JSON.stringify({
          axisDisabled: axis instanceof HTMLSelectElement ? axis.disabled : null,
          sizesVisible: sizes instanceof HTMLInputElement,
        });
      })()`,
      JSON.stringify({ axisDisabled: true, sizesVisible: true }),
    );
    await setTextInputByTestId(view, "chart-editor-series-x-values-0", "A2:A4");
    await pressKey(view, "Enter");
    await setTextInputByTestId(view, "chart-editor-series-bubble-sizes-0", "C2:C4");
    await pressKey(view, "Enter");

    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "bubble",
    );
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid^="chart-bubble-point-sheet-object-1-0-"]'))
        .map((point) => point.getAttribute('data-radius-ratio'))
        .join(',')`,
      "1,0.5",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';
        const chart = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart;
        return JSON.stringify({
          type: chart?.type,
          x: chart?.series?.[0]?.xValuesSource?.range,
          size: chart?.series?.[0]?.bubbleSizeSource?.range,
        });
      })()`,
      JSON.stringify({
        type: "bubble",
        x: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
        size: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
      }),
    );

    await setCellInputFromStore(view, 2, 2, "400");
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid^="chart-bubble-point-sheet-object-1-0-"]'))
        .map((point) => point.getAttribute('data-radius-ratio'))
        .join(',')`,
      "0.5,1",
    );

    await clickCheckboxByTestId(view, "chart-editor-include-hidden-rows");
    await view.evaluate(`(async () => {
      const { engine, session } = await import("/src/store/spreadsheet-runtime.ts");
      engine.hideRows(session.getState().activeSheetId, 2);
    })()`);
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid^="chart-bubble-point-sheet-object-1-0-"]'))
        .map((point) => point.getAttribute('data-x-value'))
        .join(',')`,
      "1",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid^="chart-bubble-point-sheet-object-1-0-"]')
        ?.getAttribute('data-radius-ratio') ?? ''`,
      "1",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-bubble-chart-failure");
    throw new Error(
      `Bun WebView bubble chart test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("infers Bubble roles from label, X, Y, and size columns in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1200,
    height: 800,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    for (const [row, col, input] of [
      [0, 0, "Bank"],
      [0, 1, "Balance"],
      [0, 2, "Cost"],
      [0, 3, "Unique"],
      [1, 0, "BP"],
      [1, 1, "200000"],
      [1, 2, "167000"],
      [1, 3, "200"],
      [2, 0, "AWB"],
      [2, 1, "300000"],
      [2, 2, "267000"],
      [2, 3, "400"],
      [3, 0, "Deel"],
      [3, 1, "262500"],
      [3, 2, "229500"],
      [3, 3, "556"],
    ] as const) {
      await setCellInputFromStore(view, row, col, input);
    }
    await setSelection(view, 0, 0, 3, 3);

    await clickButtonByLabel(view, "Insert chart");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-editor-panel"]'))`,
      "true",
    );
    await clickButtonByLabel(view, "Cost color");
    await waitForExpression(
      view,
      `String(!!document.querySelector('button[aria-label="Use Cost color #ea4335"]'))`,
      "true",
    );
    await view.click('button[aria-label="Use Cost color #ea4335"]');
    await setSelectValueByTestId(view, "chart-editor-type-select", "bubble");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "bubble",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid^="chart-bubble-point-sheet-object-1-0-"]').length)`,
      "3",
    );

    await clickByTestId(view, "chart-editor-series-toggle-0");
    await waitForExpression(
      view,
      `JSON.stringify({
        values: document.querySelector('[data-testid="chart-editor-series-values-0"]')?.value,
        x: document.querySelector('[data-testid="chart-editor-series-x-values-0"]')?.value,
        size: document.querySelector('[data-testid="chart-editor-series-bubble-sizes-0"]')?.value,
        extraSeries: !!document.querySelector('[data-testid="chart-editor-series-row-1"]'),
        empty: !!document.querySelector('[data-testid="chart-empty-state"]'),
      })`,
      JSON.stringify({
        values: "C2:C4",
        x: "B2:B4",
        size: "D2:D4",
        extraSeries: false,
        empty: false,
      }),
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';
        const chart = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart;
        return JSON.stringify({ type: chart?.type, series: chart?.series ?? null });
      })()`,
      JSON.stringify({
        type: "bubble",
        series: [
          { sourceIndex: 0 },
          { color: "#ea4335", sourceIndex: 1 },
          { sourceIndex: 2 },
        ],
      }),
    );

    await clickCheckboxByTestId(view, "chart-editor-include-hidden-rows");
    await view.evaluate(`(async () => {
      const { engine, session } = await import("/src/store/spreadsheet-runtime.ts");
      engine.hideRows(session.getState().activeSheetId, 1, 3);
    })()`);
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid^="chart-bubble-point-sheet-object-1-0-"]'))
        .map((point) => point.getAttribute('data-x-value'))
        .join(',')`,
      "",
    );
    await waitForExpression(
      view,
      `JSON.stringify({
        values: document.querySelector('[data-testid="chart-editor-series-values-0"]')?.value,
        x: document.querySelector('[data-testid="chart-editor-series-x-values-0"]')?.value,
        size: document.querySelector('[data-testid="chart-editor-series-bubble-sizes-0"]')?.value,
        extraSeries: !!document.querySelector('[data-testid="chart-editor-series-row-1"]'),
      })`,
      JSON.stringify({
        values: "C2:C4",
        x: "B2:B4",
        size: "D2:D4",
        extraSeries: false,
      }),
    );

    await setTextInputByTestId(view, "chart-editor-series-name-0", "Adjusted cost");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';
        return JSON.stringify(JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.series);
      })()`,
      JSON.stringify([
        { sourceIndex: 0 },
        { color: "#ea4335", name: "Adjusted cost", sourceIndex: 1 },
        { sourceIndex: 2 },
      ]),
    );
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid^="chart-bubble-point-sheet-object-1-0-"]'))
        .map((point) => point.getAttribute('data-x-value'))
        .join(',')`,
      "",
    );

    await setTextInputByTestId(view, "chart-editor-series-bubble-sizes-0", "D2:D4");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';
        const series = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.series ?? [];
        return JSON.stringify({
          count: series.length,
          sourceIndex: series[0]?.sourceIndex,
          x: series[0]?.xValuesSource?.range,
          size: series[0]?.bubbleSizeSource?.range,
        });
      })()`,
      JSON.stringify({
        count: 1,
        sourceIndex: 1,
        x: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
        size: { start: { row: 1, col: 3 }, end: { row: 3, col: 3 } },
      }),
    );
    await view.evaluate(`(async () => {
      const { engine, session } = await import("/src/store/spreadsheet-runtime.ts");
      engine.showRows(session.getState().activeSheetId, 1, 3);
    })()`);
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid^="chart-bubble-point-sheet-object-1-0-"]'))
        .map((point) => point.getAttribute('data-x-value'))
        .join(',')`,
      "200000,300000,262500",
    );

    await setCellInputFromStore(view, 5, 4, "10");
    await setCellInputFromStore(view, 6, 4, "20");
    await setCellInputFromStore(view, 7, 4, "30");
    await setTextInputByTestId(view, "chart-editor-series-x-values-0", "E6:E8");
    await pressKey(view, "Enter");
    await view.evaluate(`(async () => {
      const { engine, session } = await import("/src/store/spreadsheet-runtime.ts");
      engine.hideRows(session.getState().activeSheetId, 2);
    })()`);
    await waitForExpression(
      view,
      `JSON.stringify(Array.from(
        document.querySelectorAll('[data-testid^="chart-bubble-point-sheet-object-1-0-"]'),
      ).map((point) => ({
        size: point.getAttribute('data-bubble-size'),
        value: point.getAttribute('data-value'),
        x: point.getAttribute('data-x-value'),
      })))`,
      JSON.stringify([
        { size: "200", value: "167000", x: "10" },
        { size: "556", value: "229500", x: "30" },
      ]),
    );

    await view.evaluate(`(async () => {
      const { engine, session } = await import("/src/store/spreadsheet-runtime.ts");
      const sheetId = session.getState().activeSheetId;
      engine.showRows(sheetId, 2);
      engine.hideRows(sheetId, 6);
    })()`);
    await waitForExpression(
      view,
      `JSON.stringify(Array.from(
        document.querySelectorAll('[data-testid^="chart-bubble-point-sheet-object-1-0-"]'),
      ).map((point) => ({
        size: point.getAttribute('data-bubble-size'),
        value: point.getAttribute('data-value'),
        x: point.getAttribute('data-x-value'),
      })))`,
      JSON.stringify([
        { size: "200", value: "167000", x: "10" },
        { size: "556", value: "229500", x: "30" },
      ]),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-bubble-inference-failure");
    throw new Error(
      `Bun WebView Bubble inference test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("preserves durable chart identity through hidden series, history, and Pie conversion", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1200,
    height: 800,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    for (const [row, col, input] of [
      [0, 0, "Month"],
      [0, 1, "Revenue"],
      [0, 2, "Cost"],
      [1, 0, "Jan"],
      [1, 1, "10"],
      [1, 2, "4"],
      [2, 0, "Feb"],
      [2, 1, "15"],
      [2, 2, "6"],
    ] as const) {
      await setCellInputFromStore(view, row, col, input);
    }
    await setSelection(view, 0, 0, 2, 2);
    await clickButtonByLabel(view, "Insert chart");
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid^="chart-editor-series-row-"]').length)`,
      "2",
    );

    await clickCheckboxByTestId(view, "chart-editor-include-hidden-columns");
    await view.evaluate(`(async () => {
      const { engine, session } = await import("/src/store/spreadsheet-runtime.ts");
      engine.hideColumns(session.getState().activeSheetId, 1);
    })()`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-series-sheet-object-1-0"]')?.textContent?.trim() ?? ''`,
      "Cost",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid^="chart-editor-series-row-"]').length)`,
      "1",
    );

    await view.click('[data-inspector-tab="setup"]');
    await clickButtonByLabel(view, "Cost color");
    await waitForExpression(
      view,
      `String(!!document.querySelector('button[aria-label="Use Cost color #ea4335"]'))`,
      "true",
    );
    await view.click('button[aria-label="Use Cost color #ea4335"]');
    const durableSeries = JSON.stringify([
      { sourceIndex: 0 },
      { color: "#ea4335", sourceIndex: 1 },
    ]);
    await waitForExpression(
      view,
      `JSON.stringify(JSON.parse(localStorage.getItem('msheet-data') ?? '{}')
        .sheetObjects?.['sheet-object-1']?.chart?.series ?? null)`,
      durableSeries,
    );

    await view.evaluate(`(async () => {
      const { session } = await import("/src/store/spreadsheet-runtime.ts");
      session.undo();
    })()`);
    await waitForExpression(
      view,
      `JSON.stringify(JSON.parse(localStorage.getItem('msheet-data') ?? '{}')
        .sheetObjects?.['sheet-object-1']?.chart?.series ?? null)`,
      "null",
    );
    await view.evaluate(`(async () => {
      const { session } = await import("/src/store/spreadsheet-runtime.ts");
      session.redo();
    })()`);
    await waitForExpression(
      view,
      `JSON.stringify(JSON.parse(localStorage.getItem('msheet-data') ?? '{}')
        .sheetObjects?.['sheet-object-1']?.chart?.series ?? null)`,
      durableSeries,
    );

    await setSelectValueByTestId(view, "chart-editor-type-select", "pie");
    await waitForExpression(
      view,
      `JSON.stringify((() => {
        const chart = JSON.parse(localStorage.getItem('msheet-data') ?? '{}')
          .sheetObjects?.['sheet-object-1']?.chart;
        return { type: chart?.type, series: chart?.series };
      })())`,
      JSON.stringify({
        type: "pie",
        series: [
          { color: "#ea4335", sourceIndex: 1 },
          { color: "#4285f4", sourceIndex: 0 },
        ],
      }),
    );
    await view.evaluate(`(async () => {
      const { engine, session } = await import("/src/store/spreadsheet-runtime.ts");
      engine.showColumns(session.getState().activeSheetId, 1);
    })()`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-slice-sheet-object-1-0"]')?.getAttribute('data-value') ?? ''`,
      "4",
    );

    await setSelectValueByTestId(view, "chart-editor-type-select", "doughnut");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "doughnut",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="chart-slice-sheet-object-1-0"]').length)`,
      "2",
    );

    await view.evaluate(`(async () => {
      const { session } = await import("/src/store/spreadsheet-runtime.ts");
      session.undo();
    })()`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "pie",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="chart-slice-sheet-object-1-0"]').length)`,
      "1",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-chart-identity-hardening-failure");
    throw new Error(
      `Bun WebView chart identity hardening test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 45_000);
