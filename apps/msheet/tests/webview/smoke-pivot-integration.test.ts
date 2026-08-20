import { test } from "bun:test";
import { buildDateSerial } from "@msheet/core/temporal";
import { captureFailure, clickCell, ensureWebviewTmpDir, navigateEnglishSpreadsheet, origin, pressKey, setCellInputFromStore, setSelection, waitForExpression, waitForFormulaBarValue, waitForGridLayoutReady } from "./harness";
import {
  clickButtonByLabel,
  pointerDragPivotField,
  populateActivePivotWithAutomaticFields,
  setSelectValueByTestId,
} from "./smoke-test-helpers";

test("completes the PivotTable M2 acceptance scenario across reload", async () => {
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
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      runtime.getSpreadsheetRuntime().engine.setSettings({
        dateOrderPreference: 'ymd',
      });
    })()`);

    const rows = [
      ["Date", "Region", "Product", "Units", "Sales", "Raw Date"],
      ["=F2", "East", "A", "2", "20", "2026-01-01"],
      ["=F3", "East", "B", "4", "40", "2026-01-02"],
      ["=F4", "West", "A", "6", "60", "2026-01-03"],
      ["=F5", "West", "B", "8", "80", "2026-01-04"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const sourceSheetId = engine.getState().sheetOrder[0];
      engine.formatCells(sourceSheetId, [
        { row: 1, col: 0 },
        { row: 2, col: 0 },
        { row: 3, col: 0 },
        { row: 4, col: 0 },
      ], { displayFormat: 'yyyy-mm-dd' });
    })()`);
    await setSelection(view, 0, 0, 4, 4);

    await clickButtonByLabel(view, "Insert PivotTable");
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const sourceSheetId = engine.getState().sheetOrder[0];
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          calculatedSource: engine.getCellData(sourceSheetId, 1, 0)?.source?.kind
            ?? null,
          fields: model?.fields.map((field) => ({
            name: field.name,
            kind: field.kind,
          })) ?? [],
          rows: model?.areas.rows.map((item) => item.label) ?? [],
          values: model?.areas.values.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({
        calculatedSource: "formula",
        fields: [
          { name: "Date", kind: "date" },
          { name: "Region", kind: "text" },
          { name: "Product", kind: "text" },
          { name: "Units", kind: "number" },
          { name: "Sales", kind: "number" },
        ],
        rows: ["Date", "Region", "Product"],
        values: ["Sum of Units", "Sum of Sales"],
      }),
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : undefined;
        const label = state?.layout?.cells.find(
          (cell) => cell.role === 'grandTotalLabel',
        )?.value;
        const firstDateMember = state?.layout?.cells.find(
          (cell) => cell.fieldId === 'pivot-source-1:field:1'
            && cell.role === 'rowMember',
        );
        return JSON.stringify({
          grandTotal: label ?? null,
          dateSource: firstDateMember?.source ?? null,
        });
      })()`,
      JSON.stringify({
        grandTotal: "Grand Total",
        dateSource: { kind: "temporal", temporalKind: "date" },
      }),
    );

    await clickButtonByLabel(view, "Remove Sum of Units");
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        return JSON.stringify(binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()
          ?.areas.values.map((item) => item.label) ?? []);
      })()`,
      JSON.stringify(["Sum of Sales"]),
    );
    await setSelectValueByTestId(
      view,
      "pivot-add-pivot-source-1:field:4",
      "values",
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        return JSON.stringify(binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()
          ?.areas.values.map((item) => item.label) ?? []);
      })()`,
      JSON.stringify(["Sum of Sales", "Sum of Units"]),
    );
    await view.click(
      '[data-testid="pivot-configure-pivot-source-1:measure:2"]',
    );
    await setSelectValueByTestId(
      view,
      "pivot-aggregation-pivot-source-1:measure:2",
      "average",
    );

    await pointerDragPivotField(
      view,
      "pivot-drag-item-pivot-source-1:field:3",
      "columns",
      0,
    );
    await pointerDragPivotField(
      view,
      "pivot-drag-item-pivot-source-1:field:1",
      "filters",
      0,
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const areas = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()?.areas;
        return JSON.stringify({
          filters: areas?.filters.map((item) => item.label) ?? [],
          columns: areas?.columns.map((item) => item.label) ?? [],
          rows: areas?.rows.map((item) => item.label) ?? [],
          values: areas?.values.map((item) => ({
            label: item.label,
            aggregation: item.aggregation,
          })) ?? [],
        });
      })()`,
      JSON.stringify({
        filters: ["Date"],
        columns: ["Product"],
        rows: ["Region"],
        values: [
          { label: "Average of Sales", aggregation: "average" },
          { label: "Sum of Units", aggregation: "sum" },
        ],
      }),
    );

    await view.click('[data-testid^="pivot-table-filter-anchor-"]');
    await waitForExpression(
      view,
      `JSON.stringify(Array.from(
        document.querySelectorAll('[data-testid^="pivot-table-filter-member-"] label'),
      ).map((label) => label.textContent?.trim() ?? ''))`,
      JSON.stringify([
        "2026-01-01",
        "2026-01-02",
        "2026-01-03",
        "2026-01-04",
      ]),
    );
    await view.click(
      '[data-testid="pivot-table-filter-member-2"] input[type="checkbox"]',
    );
    await view.click(
      '[data-testid="pivot-table-filter-member-3"] input[type="checkbox"]',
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
      JSON.stringify({ active: true, selected: 2 }),
    );

    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const sourceSheetId = engine.getState().sheetOrder[0];
      engine.setCellInput(sourceSheetId, 1, 4, '100');
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const result = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)?.result
          : undefined;
        const values = result?.cells
          .filter((cell) => cell.role === 'value'
            && cell.coordinates.measureId === 'pivot-source-1:measure:2')
          .map((cell) => Number(cell.value?.value ?? cell.value))
          .filter(Number.isFinite)
          .sort((left, right) => left - right) ?? [];
        return JSON.stringify(values);
      })()`,
      JSON.stringify([20, 40]),
    );
    await view.click('[data-testid="pivot-table-command-trigger"]');
    await view.click('[data-testid="pivot-table-refresh"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const result = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)?.result
          : undefined;
        const values = result?.cells
          .filter((cell) => cell.role === 'value'
            && cell.coordinates.measureId === 'pivot-source-1:measure:2')
          .map((cell) => Number(cell.value?.value ?? cell.value))
          .filter(Number.isFinite)
          .sort((left, right) => left - right) ?? [];
        return JSON.stringify(values);
      })()`,
      JSON.stringify([40, 100]),
    );

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : undefined;
        const generatedCell = state?.layout?.cells.find(
          (cell) => cell.role === 'value'
            && cell.measureId === 'pivot-source-1:measure:2'
            && cell.value !== null,
        );
        if (!pivotTable || !state?.region || !generatedCell) return '';

        const generatedRow = state.region.anchor.row + generatedCell.offset.row;
        const generatedCol = state.region.anchor.col + generatedCell.offset.col;
        const sheetName = engine.getState().sheets[pivotTable.sheetId]?.name;
        const reference = String.fromCharCode(65 + generatedCol)
          + String(generatedRow + 1);
        const sourceSheetId = engine.getState().sheetOrder[0];
        engine.setCellInput(sourceSheetId, 0, 6, \`=\${sheetName}!\${reference}\`);
        const formulaCell = engine.getCellData(sourceSheetId, 0, 6);
        const generated = engine.getCellData(
          pivotTable.sheetId,
          generatedRow,
          generatedCol,
        );
        return JSON.stringify({
          input: formulaCell?.input ?? '',
          formulaValue: Number(formulaCell?.value?.value ?? formulaCell?.value),
          generatedValue: Number(generated?.value?.value ?? generated?.value),
        });
      })()`,
      JSON.stringify({
        input: "=Sheet2!B3",
        formulaValue: 100,
        generatedValue: 100,
      }),
    );

    await pointerDragPivotField(
      view,
      "pivot-drag-item-pivot-source-1:field:3",
      "rows",
      1,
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
      JSON.stringify({ rows: ["Region", "Product"], columns: [] }),
    );
    await view.evaluate(`(async () => {
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      binding.getSpreadsheetSessionRuntimeBinding().session.undo();
    })()`);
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
      JSON.stringify({ rows: ["Region"], columns: ["Product"] }),
    );
    await view.evaluate(`(async () => {
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      binding.getSpreadsheetSessionRuntimeBinding().session.redo();
    })()`);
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
      JSON.stringify({ rows: ["Region", "Product"], columns: [] }),
    );

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : undefined;
        const generatedCell = state?.layout?.cells.find(
          (cell) => cell.role === 'value'
            && cell.measureId === 'pivot-source-1:measure:2'
            && cell.value !== null,
        );
        if (!pivotTable || !state?.region || !generatedCell) return '';

        const generatedRow = state.region.anchor.row + generatedCell.offset.row;
        const generatedCol = state.region.anchor.col + generatedCell.offset.col;
        const sheetName = engine.getState().sheets[pivotTable.sheetId]?.name;
        const reference = String.fromCharCode(65 + generatedCol)
          + String(generatedRow + 1);
        const sourceSheetId = engine.getState().sheetOrder[0];
        engine.setCellInput(sourceSheetId, 0, 6, \`=\${sheetName}!\${reference}\`);
        const formulaCell = engine.getCellData(sourceSheetId, 0, 6);
        const generated = engine.getCellData(
          pivotTable.sheetId,
          generatedRow,
          generatedCol,
        );
        return JSON.stringify({
          input: formulaCell?.input ?? '',
          formulaValue: Number(formulaCell?.value?.value ?? formulaCell?.value),
          generatedValue: Number(generated?.value?.value ?? generated?.value),
        });
      })()`,
      JSON.stringify({
        input: "=Sheet2!C2",
        formulaValue: 100,
        generatedValue: 100,
      }),
    );

    await waitForExpression(
      view,
      `(() => {
        const data = JSON.parse(localStorage.getItem('msheet-data') ?? '{}');
        const pivotTable = Object.values(data.pivotTables ?? {})[0];
        const sourceSheetId = data.sheetOrder?.[0];
        return JSON.stringify({
          pivotTables: Object.keys(data.pivotTables ?? {}).length,
          pivotSources: Object.keys(data.pivotSources ?? {}).length,
          rows: pivotTable?.definition?.rowFieldIds ?? [],
          formula: data.sheets?.[sourceSheetId]?.cells?.['0,6']?.input ?? '',
        });
      })()`,
      JSON.stringify({
        pivotTables: 1,
        pivotSources: 1,
        rows: [
          "pivot-source-1:field:2",
          "pivot-source-1:field:3",
        ],
        formula: "=Sheet2!C2",
      }),
      6_000,
    );

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForGridLayoutReady(view);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const sourceSheetId = engine.getState().sheetOrder[0];
        const formulaCell = engine.getCellData(sourceSheetId, 0, 6);
        const calculatedDateCell = engine.getCellData(sourceSheetId, 1, 0);
        const resultState = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : undefined;
        const label = pivotTable
          ? resultState?.layout?.cells.find(
              (cell) => cell.role === 'grandTotalLabel',
            )?.value
          : null;
        return JSON.stringify({
          pivotTables: Object.keys(engine.getPivotTables()).length,
          pivotSources: Object.keys(engine.getPivotSources()).length,
          rows: pivotTable?.definition.rowFieldIds ?? [],
          filters: pivotTable?.definition.filters.map(
            (filter) => filter.items.length,
          ) ?? [],
          measures: pivotTable?.definition.measures.map((measure) => ({
            fieldId: measure.sourceFieldId,
            summarizeBy: measure.summarizeBy,
          })) ?? [],
          formula: formulaCell?.input ?? '',
          formulaValue: Number(formulaCell?.value?.value ?? formulaCell?.value),
          calculatedDateSource: calculatedDateCell?.source?.kind ?? null,
          dateKind: resultState?.sourceFields?.find(
            (field) => field.id === 'pivot-source-1:field:1',
          )?.kind ?? null,
          grandTotal: label ?? null,
        });
      })()`,
      JSON.stringify({
        pivotTables: 1,
        pivotSources: 1,
        rows: [
          "pivot-source-1:field:2",
          "pivot-source-1:field:3",
        ],
        filters: [2],
        measures: [
          {
            fieldId: "pivot-source-1:field:5",
            summarizeBy: "average",
          },
          {
            fieldId: "pivot-source-1:field:4",
            summarizeBy: "sum",
          },
        ],
        formula: "=Sheet2!C2",
        formulaValue: 100,
        calculatedDateSource: "formula",
        dateKind: "date",
        grandTotal: "Grand Total",
      }),
      8_000,
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-m2-acceptance-failure",
    );
    throw new Error(
      `Bun WebView PivotTable M2 acceptance test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 45_000);

test("keeps named ranges and charts bound to the latest PivotTable result", async () => {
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
      ["North", "10"],
      ["South", "20"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 2, 1);
    await view.evaluate(`(async () => {
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      const session = binding.getSpreadsheetSessionRuntimeBinding().session;
      const created = session.pivotTables.createFromSelection();
      if (!created.ok) throw new Error('Expected PivotTable creation to succeed');
      session.sheets.setActiveSheet(created.pivotTable.sheetId);
    })()`);
    await populateActivePivotWithAutomaticFields(view);
    const regionJson = await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const state = runtime.getSpreadsheetRuntime().engine
        .getPivotTableResultState('pivot-table-1');
      if (!state?.region) throw new Error('Expected PivotTable result region');
      return JSON.stringify(state.region.range);
    })()`);
    const region = JSON.parse(String(regionJson)) as {
      start: { row: number; col: number };
      end: { row: number; col: number };
    };
    await waitForGridLayoutReady(view);
    await setSelection(
      view,
      region.start.row,
      region.start.col,
      region.end.row,
      region.end.col,
    );

    await view.click('input[aria-label="Name box"]');
    await view.evaluate(`(() => {
      const input = document.querySelector('input[aria-label="Name box"]');
      if (!(input instanceof HTMLInputElement)) throw new Error('Missing name box');
      input.value = '';
      input.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);
    await view.type("PivotReport");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        return JSON.stringify(runtime.getSpreadsheetRuntime().engine
          .getNamedRange('PivotReport')?.source ?? null);
      })()`,
      JSON.stringify({ kind: "pivotTableResult", pivotTableId: "pivot-table-1" }),
    );

    await clickButtonByLabel(view, "Insert chart");
    await waitForExpression(
      view,
      `(() => {
        const kind = document.querySelector('[data-testid="chart-editor-source-kind-select"]');
        const pivot = document.querySelector('[data-testid="chart-editor-source-pivot-table-select"]');
        return JSON.stringify({
          kind: kind instanceof HTMLSelectElement ? kind.value : '',
          pivot: pivot instanceof HTMLSelectElement ? pivot.value : '',
        });
      })()`,
      JSON.stringify({ kind: "pivotTableResult", pivot: "pivot-table-1" }),
    );
    await setSelectValueByTestId(view, "chart-editor-source-kind-select", "range");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        return runtime.getSpreadsheetRuntime().engine
          .getSheetObject('sheet-object-1')?.chart?.source?.kind ?? '';
      })()`,
      "range",
    );
    await setSelectValueByTestId(
      view,
      "chart-editor-source-kind-select",
      "pivotTableResult",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        return JSON.stringify(runtime.getSpreadsheetRuntime().engine
          .getSheetObject('sheet-object-1')?.chart?.source ?? null);
      })()`,
      JSON.stringify({
        kind: "pivotTableResult",
        pivotTableId: "pivot-table-1",
        orientation: "columns",
      }),
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-bar-sheet-object-1-0-2"]')?.getAttribute('data-value') ?? ''`,
      "30",
    );

    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const pivotTable = engine.getPivotTable('pivot-table-1');
      if (!pivotTable) throw new Error('Missing PivotTable');
      const updated = engine.updatePivotTableDefinition(pivotTable.id, {
        ...pivotTable.definition,
        grandTotalMode: 'off',
      });
      if (!updated.ok) throw new Error('Expected PivotTable reshape to succeed');
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const name = engine.getNamedRange('PivotReport');
        const chart = engine.getSheetObject('sheet-object-1');
        return JSON.stringify({
          end: name?.end ?? null,
          source: chart?.chart?.source ?? null,
          grandTotalBar: !!document.querySelector(
            '[data-testid="chart-bar-sheet-object-1-0-2"]',
          ),
        });
      })()`,
      JSON.stringify({
        end: { row: 2, col: 1 },
        source: {
          kind: "pivotTableResult",
          pivotTableId: "pivot-table-1",
          orientation: "columns",
        },
        grandTotalBar: false,
      }),
    );
    await captureFailure(view, "pivot-result-consumers");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-result-consumers-failure",
    );
    throw new Error(
      `Bun WebView PivotTable result-consumer test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 25_000);

test("generates GETPIVOTDATA when a formula points at a PivotTable value", async () => {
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
      ["North", "10"],
      ["South", "20"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 2, 1);
    await view.evaluate(`(async () => {
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      const session = binding.getSpreadsheetSessionRuntimeBinding().session;
      const created = session.pivotTables.createFromSelection();
      if (!created.ok) throw new Error('Expected PivotTable creation to succeed');
      session.sheets.setActiveSheet(created.pivotTable.sheetId);
    })()`);
    await populateActivePivotWithAutomaticFields(view);
    const targetJson = await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const state = engine.getPivotTableResultState('pivot-table-1');
      const cell = state?.layout?.cells.find((candidate) => (
        candidate.role === 'value'
        && candidate.coordinates?.row.some(
          (member) => member.displayValue === 'North',
        )
      ));
      if (!state?.region || !cell) throw new Error('Expected PivotTable value cell');
      return JSON.stringify({
        row: state.region.anchor.row + cell.offset.row,
        col: state.region.anchor.col + cell.offset.col,
      });
    })()`);
    const target = JSON.parse(String(targetJson)) as { row: number; col: number };
    await waitForGridLayoutReady(view);

    await clickCell(view, 0, 5);
    await view.click('textarea[aria-label="Formula bar"]');
    await view.type("=");
    await waitForFormulaBarValue(view, "=");
    await clickCell(view, target.row, target.col);

    const generated = '=GETPIVOTDATA("Sum of Sales",$A$1,"Region","North")';
    await waitForFormulaBarValue(view, generated);
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const sheetId = binding.getSpreadsheetSessionRuntimeBinding()
          .session.getState().activeSheetId;
        const cell = engine.getCellData(sheetId, 0, 5);
        return JSON.stringify({
          input: cell?.input ?? '',
          value: Number(cell?.value?.value ?? cell?.value),
        });
      })()`,
      JSON.stringify({ input: generated, value: 10 }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-getpivotdata-reference-failure",
    );
    throw new Error(
      `Bun WebView PivotTable formula-reference test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 25_000);

test("renders and operates a floating Pivot slicer", async () => {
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
      ["East", "Apples", "10"],
      ["East", "Pears", "20"],
      ["West", "Apples", "5"],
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

    await view.click('[data-testid="pivot-slicer-insert-trigger"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-slicer-insert-menu"]'))`,
      "true",
    );
    await view.click('[data-testid="pivot-slicer-insert-pivot-source-1:field:1"]');
    await waitForExpression(
      view,
      `JSON.stringify((() => {
        const slicer = document.querySelector('[data-testid="pivot-slicer-sheet-object-1"]');
        const grid = document.querySelector('[data-testid="grid-root"]');
        if (!(slicer instanceof HTMLElement) || !(grid instanceof HTMLElement)) {
          return { visible: false };
        }
        const rect = slicer.getBoundingClientRect();
        const gridRect = grid.getBoundingClientRect();
        return {
          members: slicer.querySelectorAll('[role="option"]').length,
          pointerEvents: getComputedStyle(slicer).pointerEvents,
          visible: rect.right > gridRect.left && rect.left < gridRect.right,
          width: Math.round(rect.width),
        };
      })())`,
      JSON.stringify({
        members: 2,
        pointerEvents: "auto",
        visible: true,
        width: 218,
      }),
    );

    await view.click('[data-member-key="string:4:East"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const pivot = runtime.getSpreadsheetRuntime().engine.getPivotTable('pivot-table-1');
        const filter = pivot?.definition.filters.find((entry) => entry.kind === 'slicerItems');
        return JSON.stringify({
          items: filter?.kind === 'slicerItems' ? filter.items : [],
          summary: document.querySelector('[data-testid="pivot-slicer-sheet-object-1"]')
            ?.textContent?.includes('1 of 2 selected') ?? false,
        });
      })()`,
      JSON.stringify({ items: ["West"], summary: true }),
    );

    await view.click('[data-testid="pivot-slicer-connections-sheet-object-1"]');
    await waitForExpression(
      view,
      `JSON.stringify({
        checked: document.querySelector(
          '[data-testid="pivot-slicer-connection-sheet-object-1-pivot-table-1"]',
        )?.getAttribute('aria-checked') ?? '',
        menu: !!document.querySelector(
          '[data-testid="pivot-slicer-connection-menu-sheet-object-1"]',
        ),
      })`,
      JSON.stringify({ checked: "true", menu: true }),
    );

    await view.click('[data-testid="pivot-slicer-clear-sheet-object-1"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const pivot = runtime.getSpreadsheetRuntime().engine.getPivotTable('pivot-table-1');
        return JSON.stringify({
          filters: pivot?.definition.filters ?? [],
          summary: document.querySelector('[data-testid="pivot-slicer-sheet-object-1"]')
            ?.textContent?.includes('All items') ?? false,
        });
      })()`,
      JSON.stringify({ filters: [], summary: true }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-slicer-failure",
    );
    throw new Error(
      `Bun WebView Pivot slicer test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 25_000);

test("renders and operates a floating Pivot timeline", async () => {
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
      ["Date", "Product", "Sales"],
      [String(buildDateSerial(2024, 1, 5)), "Apples", "10"],
      [String(buildDateSerial(2024, 2, 10)), "Pears", "20"],
      [String(buildDateSerial(2024, 4, 2)), "Apples", "30"],
      [String(buildDateSerial(2025, 1, 10)), "Pears", "40"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const sheetId = binding.getSpreadsheetSessionRuntimeBinding()
        .session.getState().activeSheetId;
      engine.formatCells(
        sheetId,
        [1, 2, 3, 4].map((row) => ({ row, col: 0 })),
        { displayFormat: 'yyyy-mm-dd' },
      );
    })()`);
    await setSelection(view, 0, 0, 4, 2);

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

    await view.click('[data-testid="pivot-timeline-insert-trigger"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-timeline-insert-menu"]'))`,
      "true",
    );
    await view.click('[data-testid="pivot-timeline-insert-pivot-source-1:field:1"]');
    await waitForExpression(
      view,
      `JSON.stringify((() => {
        const timeline = document.querySelector(
          '[data-testid="pivot-slicer-sheet-object-1"]',
        );
        const grid = document.querySelector('[data-testid="grid-root"]');
        if (!(timeline instanceof HTMLElement) || !(grid instanceof HTMLElement)) {
          return { visible: false };
        }
        const rect = timeline.getBoundingClientRect();
        const gridRect = grid.getBoundingClientRect();
        return {
          buckets: timeline.querySelectorAll('[data-bucket-key]').length,
          level: timeline.querySelector('select')?.value ?? '',
          pointerEvents: getComputedStyle(timeline).pointerEvents,
          visible: rect.right > gridRect.left && rect.left < gridRect.right,
          wide: rect.width >= 400,
        };
      })())`,
      JSON.stringify({
        buckets: 4,
        level: "month",
        pointerEvents: "auto",
        visible: true,
        wide: true,
      }),
    );

    await view.click('[data-bucket-key="month:2024-04"]');
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const session = binding.getSpreadsheetSessionRuntimeBinding().session;
        const model = session.sheetObjects.getPivotSlicerReadModel('sheet-object-1');
        return JSON.stringify({
          end: model?.timeline?.selectedEndBucketKey ?? null,
          selected: model?.selectedMemberKeys.length ?? 0,
          start: model?.timeline?.selectedStartBucketKey ?? null,
          summary: document.querySelector('[data-testid="pivot-slicer-sheet-object-1"]')
            ?.textContent?.includes('1 of 4 selected') ?? false,
        });
      })()`,
      JSON.stringify({
        end: "month:2024-04",
        selected: 1,
        start: "month:2024-04",
        summary: true,
      }),
    );

    await view.evaluate(`(() => {
      const bucket = document.querySelector('[data-bucket-key="month:2025-01"]');
      if (!(bucket instanceof HTMLButtonElement)) throw new Error('Missing range bucket');
      bucket.dispatchEvent(new MouseEvent('click', {
        bubbles: true,
        cancelable: true,
        shiftKey: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.sheetObjects.getPivotSlicerReadModel('sheet-object-1');
        return JSON.stringify({
          end: model?.timeline?.selectedEndBucketKey ?? null,
          selected: model?.selectedMemberKeys.length ?? 0,
          start: model?.timeline?.selectedStartBucketKey ?? null,
        });
      })()`,
      JSON.stringify({
        end: "month:2025-01",
        selected: 2,
        start: "month:2024-04",
      }),
    );

    await setSelectValueByTestId(
      view,
      "pivot-timeline-level-sheet-object-1",
      "year",
    );
    await waitForExpression(
      view,
      `JSON.stringify({
        buckets: document.querySelectorAll('[data-bucket-key]').length,
        level: document.querySelector(
          '[data-testid="pivot-timeline-level-sheet-object-1"]',
        )?.value ?? '',
      })`,
      JSON.stringify({ buckets: 2, level: "year" }),
    );

    await view.click('[data-testid="pivot-slicer-clear-sheet-object-1"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const pivot = runtime.getSpreadsheetRuntime().engine.getPivotTable('pivot-table-1');
        return JSON.stringify({
          filters: pivot?.definition.filters ?? [],
          summary: document.querySelector('[data-testid="pivot-slicer-sheet-object-1"]')
            ?.textContent?.includes('All items') ?? false,
        });
      })()`,
      JSON.stringify({ filters: [], summary: true }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-timeline-failure",
    );
    throw new Error(
      `Bun WebView Pivot timeline test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 25_000);

test("renders a synchronized PivotChart without report totals", async () => {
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
      ["East", "Apples", "10"],
      ["East", "Pears", "20"],
      ["West", "Apples", "5"],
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
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const pivot = engine.getPivotTable('pivot-table-1');
      if (!pivot) throw new Error('Missing PivotTable');
      const result = engine.updatePivotTableDefinition(pivot.id, {
        ...pivot.definition,
        rowFieldIds: ['pivot-source-1:field:1'],
        columnFieldIds: [],
      });
      if (!result.ok) throw new Error('Unable to configure PivotTable');
    })()`);

    await view.click('[data-testid="pivot-chart-insert-trigger"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const object = engine.getSheetObject('sheet-object-1');
        const data = engine.getResolvedChartData('sheet-object-1');
        const overlay = document.querySelector('[data-testid="sheet-object-sheet-object-1"]');
        const grid = document.querySelector('[data-testid="grid-root"]');
        if (!(overlay instanceof HTMLElement) || !(grid instanceof HTMLElement)) {
          return JSON.stringify({ visible: false });
        }
        const rect = overlay.getBoundingClientRect();
        const gridRect = grid.getBoundingClientRect();
        return JSON.stringify({
          bars: document.querySelectorAll('[data-testid^="chart-bar-sheet-object-1-"]').length,
          categories: data?.categories ?? [],
          fields: document.querySelectorAll('[data-testid="pivot-chart-fields-sheet-object-1"] button').length,
          marker: object?.chart?.pivotChart === true,
          pointerEvents: getComputedStyle(overlay).pointerEvents,
          series: data?.series.map((entry) => ({ name: entry.name, values: entry.values })) ?? [],
          title: document.querySelector('[data-testid="chart-editor-panel"]')
            ?.getAttribute('aria-label') ?? '',
          visible: rect.right > gridRect.left && rect.left < gridRect.right,
        });
      })()`,
      JSON.stringify({
        bars: 2,
        categories: ["East", "West"],
        fields: 2,
        marker: true,
        pointerEvents: "auto",
        series: [{ name: "Sum of Sales", values: [30, 5] }],
        title: "PivotChart",
        visible: true,
      }),
    );

    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const pivot = engine.getPivotTable('pivot-table-1');
      if (!pivot) throw new Error('Missing PivotTable');
      const result = engine.updatePivotTableDefinition(pivot.id, {
        ...pivot.definition,
        columnFieldIds: ['pivot-source-1:field:2'],
      });
      if (!result.ok) throw new Error('Unable to reshape PivotTable');
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const data = engine.getResolvedChartData('sheet-object-1');
        return JSON.stringify({
          categories: data?.categories ?? [],
          legend: document.querySelector(
            '[data-testid="pivot-chart-fields-sheet-object-1"] [data-field-area="legend"]',
          )?.textContent?.includes('Product') ?? false,
          series: data?.series.map((entry) => ({ name: entry.name, values: entry.values })) ?? [],
        });
      })()`,
      JSON.stringify({
        categories: ["East", "West"],
        legend: true,
        series: [
          { name: "Apples", values: [10, 5] },
          { name: "Pears", values: [20, null] },
        ],
      }),
    );

    await view.click(
      '[data-testid="pivot-chart-fields-sheet-object-1"] [data-field-area="axis"]',
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const state = binding.getSpreadsheetSessionRuntimeBinding().session.getState();
        return JSON.stringify({
          chartEditor: !!document.querySelector('[data-testid="chart-editor-panel"]'),
          fieldList: !!document.querySelector('[data-testid="pivot-table-field-list"]'),
          selectedObjectId: state.selectedSheetObjectId,
        });
      })()`,
      JSON.stringify({
        chartEditor: false,
        fieldList: true,
        selectedObjectId: null,
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-chart-failure",
    );
    throw new Error(
      `Bun WebView PivotChart test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 25_000);
