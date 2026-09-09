import { describe, expect, it } from "vitest";
import type { CellValue } from "@msheet/core/types";
import { SpreadsheetError, ErrorType, isError } from "@msheet/core/errors";
import { cellKey } from "@msheet/core/cell-address";
import { createBorderEdgeKey } from "@msheet/core/borders";
import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import {
  SpreadsheetEngine,
  type EngineOptions,
  type PersistenceAdapter,
  type PersistedState,
} from "../SpreadsheetEngine";
import { coerceToNumeric } from "@msheet/formula/coercion";
import type { FormulaFunctionDefinition } from "@msheet/formula/function-definition";
import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { getEffectiveCellFormat } from "@msheet/conditional-formatting";
import {
  materializeFormulaResult,
  type FormulaResult,
} from "@msheet/formula/reference-value";

const TEST_DOUBLEUP_FUNCTION: FormulaFunctionDefinition = {
  id: "doubleup",
  canonicalName: "DOUBLEUP",
  category: "test",
  parameters: [{ kind: "numeric" }],
  signature: {
    parameters: [{ id: "value" }],
  },
  impl(args, ctx, evaluate) {
    const valueNode = args[0];
    if (!valueNode) return ctx.numeric.fromNumber(0);

    const value = evaluate(valueNode, ctx);
    if (isError(value)) return value;

    const numericValue = coerceToNumeric(value, ctx.numeric);
    if (isError(numericValue)) return numericValue;

    return ctx.numeric.mul(numericValue, ctx.numeric.fromNumber(2));
  },
};

const TEST_DOUBLEUP_FUNCTION_PACK: FormulaFunctionPack = {
  name: "test-doubleup",
  functions: [TEST_DOUBLEUP_FUNCTION],
};

function createWorkbook(options: Partial<EngineOptions> = {}): SpreadsheetEngine {
  return new SpreadsheetEngine({
    persistence: null,
    rows: 20,
    cols: 10,
    ...options,
  });
}

function createPersistedWorkbookHarness() {
  let persistedState: PersistedState | null = null;
  const persistence: PersistenceAdapter = {
    load: () => persistedState,
    save: (state) => {
      persistedState = JSON.parse(JSON.stringify(state)) as PersistedState;
    },
  };
  return {
    persistence,
    get persistedState() {
      return persistedState;
    },
  };
}

function firstSheetId(engine: SpreadsheetEngine): string {
  return engine.getState().sheetOrder[0];
}

function unwrapCellValue(value: CellValue | FormulaResult): string | number | boolean | null | object {
  value = materializeFormulaResult(value);
  return isNumericValue(value) ? numericToApproxNumber(value) : value;
}

function cellValue(
  engine: SpreadsheetEngine,
  sheetId: string,
  row: number,
  col: number,
) {
  return unwrapCellValue(engine.getCellData(sheetId, row, col)?.value ?? null);
}

function cellErrorType(
  engine: SpreadsheetEngine,
  sheetId: string,
  row: number,
  col: number,
) {
  const value = materializeFormulaResult(engine.getCellData(sheetId, row, col)?.value ?? null);
  return isError(value) ? value.type : null;
}

describe("SpreadsheetEngine workbook package", () => {
  it("recalculates dependent formulas when source cells change", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "20");
    engine.setCellInput(sheetId, 0, 2, "=A1+B1");

    expect(cellValue(engine, sheetId, 0, 2)).toBe(30);

    engine.setCellInput(sheetId, 0, 0, "5");

    expect(cellValue(engine, sheetId, 0, 2)).toBe(25);
  });

  it("preserves unrelated formula cells during dirty-root recalculation", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "=A1*2");
    engine.setCellInput(sheetId, 0, 3, "40");
    engine.setCellInput(sheetId, 0, 4, "=D1+1");
    const unrelatedFormulaCell = engine.getCellData(sheetId, 0, 4);

    engine.setCellInput(sheetId, 0, 0, "12");

    expect(cellValue(engine, sheetId, 0, 1)).toBe(24);
    expect(engine.getCellData(sheetId, 0, 4)).toBe(unrelatedFormulaCell);
    expect(cellValue(engine, sheetId, 0, 4)).toBe(41);
  });

  it("composes custom function packs into a workbook instance", () => {
    const engine = createWorkbook({
      includeDefaultFormulaFunctionPacks: false,
      formulaFunctionPacks: [TEST_DOUBLEUP_FUNCTION_PACK],
    });
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "=DOUBLEUP(21)");

    expect(cellValue(engine, sheetId, 0, 0)).toBe(42);
  });

  it("keeps unregistered custom functions isolated from other workbook instances", () => {
    const engine = createWorkbook({
      includeDefaultFormulaFunctionPacks: false,
    });
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "=DOUBLEUP(21)");

    const value = engine.getCellData(sheetId, 0, 0)?.value;
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.NAME);
  });

  it("resolves Go To references across cells, ranges, sheets, and whole axes", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    const otherSheetId = engine.addSheet();
    expect(engine.renameSheet(otherSheetId, "Sales Q1")).toBe(true);

    expect(engine.resolveGoToTarget("A1", sheetId)).toEqual({
      ok: true,
      target: {
        kind: "reference",
        sheetId,
        range: {
          start: { row: 0, col: 0 },
          end: { row: 0, col: 0 },
        },
        label: "A1",
      },
    });
    expect(engine.resolveGoToTarget("$B$2:$C$3", sheetId)).toMatchObject({
      ok: true,
      target: {
        sheetId,
        range: {
          start: { row: 1, col: 1 },
          end: { row: 2, col: 2 },
        },
        label: "B2:C3",
      },
    });
    expect(engine.resolveGoToTarget("'Sales Q1'!B4", sheetId)).toMatchObject({
      ok: true,
      target: {
        sheetId: otherSheetId,
        range: {
          start: { row: 3, col: 1 },
          end: { row: 3, col: 1 },
        },
        label: "'Sales Q1'!B4",
      },
    });
    expect(engine.resolveGoToTarget("A:C", sheetId)).toMatchObject({
      ok: true,
      target: {
        range: {
          start: { row: 0, col: 0 },
          end: { row: 19, col: 2 },
        },
        label: "A:C",
      },
    });
    expect(engine.resolveGoToTarget("2:4", sheetId)).toMatchObject({
      ok: true,
      target: {
        range: {
          start: { row: 1, col: 0 },
          end: { row: 3, col: 9 },
        },
        label: "2:4",
      },
    });
  });

  it("resolves Go To named ranges and reports invalid targets", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    expect(engine.defineNamedRange("Sales", {
      sheetId,
      start: { row: 2, col: 1 },
      end: { row: 3, col: 2 },
    })).toBe(true);
    const otherSheetId = engine.addSheet();
    expect(engine.defineNamedRange("Sales", {
      sheetId: otherSheetId,
      start: { row: 5, col: 4 },
      scope: { kind: "worksheet", sheetId: otherSheetId },
    })).toBe(true);

    expect(engine.resolveGoToTarget("sales", sheetId)).toEqual({
      ok: true,
      target: {
        kind: "namedRange",
        name: "Sales",
        sheetId,
        range: {
          start: { row: 2, col: 1 },
          end: { row: 3, col: 2 },
        },
        label: "Sales",
      },
    });
    expect(engine.resolveGoToTarget("sales", otherSheetId)).toMatchObject({
      ok: true,
      target: {
        kind: "namedRange",
        sheetId: otherSheetId,
        range: {
          start: { row: 5, col: 4 },
          end: { row: 5, col: 4 },
        },
      },
    });
    expect(engine.resolveGoToTarget("", sheetId)).toEqual({ ok: false, code: "empty" });
    expect(engine.resolveGoToTarget("MissingName", sheetId)).toEqual({ ok: false, code: "unknownName" });
    expect(engine.resolveGoToTarget("Missing!A1", sheetId)).toEqual({ ok: false, code: "unknownSheet" });
    expect(engine.resolveGoToTarget("A999", sheetId)).toEqual({ ok: false, code: "invalidReference" });
  });

  it("stores, clones, duplicates, and removes chart sheet objects", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    const object = engine.createChartSheetObject(sheetId, {
      anchor: {
        cell: { row: 2, col: 3 },
        offsetX: 16,
        offsetY: 20,
        width: 420,
        height: 260,
      },
      name: "Revenue Chart",
      title: "Revenue",
    });

    expect(object).toMatchObject({
      id: "sheet-object-1",
      kind: "chart",
      name: "Revenue Chart",
      sheetId,
      anchor: {
        cell: { row: 2, col: 3 },
        offsetX: 16,
        offsetY: 20,
        width: 420,
        height: 260,
      },
      chart: { title: "Revenue" },
      zIndex: 1,
    });
    expect(engine.getSheetObjects(sheetId)).toHaveLength(1);

    const updated = engine.updateSheetObjectAnchor(object!.id, {
      ...object!.anchor,
      width: 500,
      height: 300,
    });
    expect(updated?.anchor).toMatchObject({ width: 500, height: 300 });

    const duplicate = engine.duplicateSheetObject(object!.id);
    expect(duplicate).toMatchObject({
      id: "sheet-object-2",
      name: "Revenue Chart Copy",
      zIndex: 2,
    });
    expect(duplicate?.anchor.offsetX).toBe(40);
    expect(duplicate?.anchor.offsetY).toBe(44);

    const snapshot = engine.createDocumentSnapshot();
    const checkpoint = engine.captureDocumentHistoryCheckpoint();
    expect(snapshot.sheetObjects?.[object!.id]).toMatchObject({
      name: "Revenue Chart",
      anchor: { width: 500, height: 300 },
    });

    expect(engine.removeSheetObject(object!.id)).toBe(true);
    expect(engine.getSheetObject(object!.id)).toBeUndefined();

    expect(engine.restoreHistoryCheckpoint(checkpoint)).toBe(true);
    expect(engine.getSheetObjects(sheetId).map((candidate) => candidate.id)).toEqual([
      "sheet-object-1",
      "sheet-object-2",
    ]);
  });

  it("persists chart sheet objects", () => {
    const harness = createPersistedWorkbookHarness();
    const engine = createWorkbook({ persistence: harness.persistence });
    const sheetId = firstSheetId(engine);

    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 1, col: 1 } },
      chart: {
        type: "bubble",
        axes: {
          primaryValue: {
            maximum: 100,
            numberFormat: "$#,##0",
          },
        },
        dataOptions: {
          blankCellMode: "connect",
          includeHiddenRows: false,
        },
        legend: {
          overlay: true,
          position: "right",
        },
        seriesStyles: [
          { color: "#ABC" },
          { color: "not-a-color" },
        ],
        showTitle: false,
        style: {
          palette: ["#123", "not-a-color"],
        },
      },
      name: "Persisted Chart",
    });

    expect(harness.persistedState?.sheetObjects?.[object!.id]).toMatchObject({
      id: object!.id,
      kind: "chart",
      name: "Persisted Chart",
      chart: {
        axes: {
          primaryValue: {
            maximum: 100,
            numberFormat: "$#,##0",
          },
        },
        dataOptions: {
          blankCellMode: "connect",
          includeHiddenRows: false,
        },
        legend: {
          overlay: true,
          position: "right",
        },
        seriesStyles: [{ color: "#aabbcc" }],
        showTitle: false,
        style: {
          palette: ["#112233"],
        },
      },
    });

    const updated = engine.updateChartSpec(object!.id, {
      seriesStyles: [
        { color: "#123456" },
        {},
        { color: "#fedcba" },
      ],
    });
    expect(updated?.chart?.seriesStyles).toEqual([
      { color: "#123456" },
      {},
      { color: "#fedcba" },
    ]);

    const restored = createWorkbook({ persistence: harness.persistence });
    expect(restored.getSheetObject(object!.id)).toMatchObject({
      id: object!.id,
      name: "Persisted Chart",
      chart: {
        axes: {
          primaryValue: {
            maximum: 100,
            numberFormat: "$#,##0",
          },
        },
        dataOptions: {
          blankCellMode: "connect",
          includeHiddenRows: false,
        },
        legend: {
          overlay: true,
          position: "right",
        },
        seriesStyles: [
          { color: "#123456" },
          {},
          { color: "#fedcba" },
        ],
        showTitle: false,
        style: {
          palette: ["#112233"],
        },
      },
    });
  });

  it("resolves range-backed chart data from current cells", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Month");
    engine.setCellInput(sheetId, 0, 1, "Revenue");
    engine.setCellInput(sheetId, 0, 2, "Cost");
    engine.setCellInput(sheetId, 1, 0, "Jan");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 1, 2, "4");
    engine.setCellInput(sheetId, 2, 0, "Feb");
    engine.setCellInput(sheetId, 2, 1, "15");
    engine.setCellInput(sheetId, 2, 2, "6");

    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 4 } },
      chart: {
        source: {
          kind: "range",
          sheetId,
          range: {
            start: { row: 0, col: 0 },
            end: { row: 2, col: 2 },
          },
          orientation: "columns",
        },
        type: "column",
      },
    });

    expect(object?.chart?.source).toMatchObject({
      kind: "range",
      sheetId,
      orientation: "columns",
    });
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["Jan", "Feb"],
      categoryLabels: [
        { cell: { row: 1, col: 0 }, kind: "cell", text: "Jan" },
        { cell: { row: 2, col: 0 }, kind: "cell", text: "Feb" },
      ],
      mapping: {
        hasCategoryLabels: true,
        hasSeriesLabels: true,
        orientation: "columns",
        valueRange: {
          start: { row: 1, col: 1 },
          end: { row: 2, col: 2 },
        },
      },
      source: object!.chart!.source,
      series: [
        {
          label: { cell: { row: 0, col: 1 }, kind: "cell", text: "Revenue" },
          name: "Revenue",
          valueCells: [{ row: 1, col: 1 }, { row: 2, col: 1 }],
          values: [10, 15],
        },
        {
          label: { cell: { row: 0, col: 2 }, kind: "cell", text: "Cost" },
          name: "Cost",
          valueCells: [{ row: 1, col: 2 }, { row: 2, col: 2 }],
          values: [4, 6],
        },
      ],
    });

    engine.setCellInput(sheetId, 2, 1, "24");

    expect(engine.getResolvedChartData(object!.id)?.series[0]?.values).toEqual([10, 24]);

    const source = engine.getSheetObject(object!.id)?.chart?.source;
    expect(source?.kind).toBe("range");
    if (!source || source.kind !== "range") {
      throw new Error("Expected range-backed chart source");
    }

    const rowOriented = engine.updateChartSource(object!.id, {
      ...source,
      orientation: "rows",
    });
    expect(rowOriented?.chart?.source).toMatchObject({
      orientation: "rows",
    });
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["Revenue", "Cost"],
      source: {
        orientation: "rows",
      },
      series: [
        { name: "Jan", values: [10, 4] },
        { name: "Feb", values: [24, 6] },
      ],
    });
  });

  it("resolves table-backed chart sources by stable table and column ids", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    for (const [row, col, input] of [
      [0, 0, "Month"],
      [0, 1, "Region"],
      [0, 2, "Revenue"],
      [1, 0, "Jan"],
      [1, 1, "North"],
      [1, 2, "10"],
      [2, 0, "Feb"],
      [2, 1, "South"],
      [2, 2, "15"],
    ] as const) {
      engine.setCellInput(sheetId, row, col, input);
    }
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 2 },
    });
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: {
        source: {
          kind: "table",
          tableId: table!.id,
          columnIds: [table!.columns[0]!.id, table!.columns[2]!.id],
          orientation: "columns",
        },
      },
    });

    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["Jan", "Feb"],
      mapping: {
        valueCells: [
          [{ row: 1, col: 2 }, { row: 2, col: 2 }],
        ],
      },
      series: [{ name: "Revenue", values: [10, 15] }],
      source: {
        kind: "table",
        tableId: table!.id,
        columnIds: [table!.columns[0]!.id, table!.columns[2]!.id],
      },
    });

    expect(engine.insertTableRows(table!.id, 2)).not.toBeNull();
    engine.setCellInput(sheetId, 3, 0, "Mar");
    engine.setCellInput(sheetId, 3, 2, "22");
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["Jan", "Feb", "Mar"],
      series: [{ name: "Revenue", values: [10, 15, 22] }],
    });

    expect(engine.renameTable(table!.id, "RenamedSales")).toBe(true);
    expect(engine.getResolvedChartData(object!.id)?.series[0]?.values).toEqual([10, 15, 22]);

    engine.setCellInput(sheetId, 6, 0, "Apr");
    engine.setCellInput(sheetId, 6, 1, "30");
    engine.setCellInput(sheetId, 7, 0, "May");
    engine.setCellInput(sheetId, 7, 1, "35");
    const headerlessTable = engine.createTableFromRange(
      sheetId,
      {
        topLeft: { row: 6, col: 0 },
        bottomRight: { row: 7, col: 1 },
      },
      { hasHeaders: false },
    );
    const headerlessChart = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 6, col: 4 } },
      chart: {
        source: {
          kind: "table",
          tableId: headerlessTable!.id,
          orientation: "columns",
        },
      },
    });
    expect(engine.getResolvedChartData(headerlessChart!.id)).toMatchObject({
      categories: ["Apr", "May"],
      mapping: { hasSeriesLabels: false },
      series: [{ name: "Series B", values: [30, 35] }],
    });
  });

  it("retains explicit chart name scope across legacy document loading and name edits", () => {
    let engine = createWorkbook();
    const sheetId = firstSheetId(engine), scope = {kind: "worksheet" as const, sheetId};
    for (const [row, col, input] of [[0, 0, "Global"], [1, 0, "4"], [0, 2, "Local"], [1, 2, "9"]] as const)
      engine.setCellInput(sheetId, row, col, input);
    engine.defineNamedRange("Data", {sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 0}});
    engine.defineNamedRange("Data", {sheetId, start: {row: 0, col: 2}, end: {row: 1, col: 2}, scope});
    const object = engine.createChartSheetObject(sheetId, {anchor: {cell: {row: 3, col: 3}}, chart: {
      source: {kind: "namedRange", name: "Data", scope: {kind: "workbook"}, orientation: "columns"}}})!;
    engine = SpreadsheetEngine.fromDocument(engine.createWorkbookDocument(), {persistence: null});
    expect(engine.getResolvedChartData(object.id)?.series[0]?.values).toEqual([4]);
    expect(engine.renameNamedRange("Data", "LocalData", scope)).toBe(true);
    expect(engine.getResolvedChartData(object.id)?.series[0]?.values).toEqual([4]);
    expect(engine.renameNamedRange("Data", "GlobalData")).toBe(true);
    expect(engine.getResolvedChartData(object.id)?.series[0]?.values).toEqual([4]);
  });

  it("resolves named-range chart sources through edits and redefinition", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    for (const [row, col, input] of [
      [0, 0, "Month"],
      [0, 1, "Revenue"],
      [1, 0, "Jan"],
      [1, 1, "10"],
      [2, 0, "Feb"],
      [2, 1, "15"],
      [5, 0, "Quarter"],
      [5, 1, "Forecast"],
      [6, 0, "Q1"],
      [6, 1, "40"],
    ] as const) {
      engine.setCellInput(sheetId, row, col, input);
    }
    expect(engine.defineNamedRange("ChartData", {
      sheetId,
      start: { row: 0, col: 0 },
      end: { row: 2, col: 1 },
    })).toBe(true);
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 4 } },
      chart: {
        source: {
          kind: "namedRange",
          name: "chartdata",
          orientation: "columns",
        },
      },
    });

    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["Jan", "Feb"],
      series: [{ name: "Revenue", values: [10, 15] }],
    });

    expect(engine.insertRows(sheetId, 0)).toBe(true);
    expect(engine.getNamedRange("ChartData")).toMatchObject({
      start: { row: 1, col: 0 },
      end: { row: 3, col: 1 },
    });
    expect(engine.getResolvedChartData(object!.id)?.series[0]?.values).toEqual([10, 15]);

    expect(engine.defineNamedRange("ChartData", {
      sheetId,
      start: { row: 6, col: 0 },
      end: { row: 7, col: 1 },
    })).toBe(true);
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["Q1"],
      series: [{ name: "Forecast", values: [40] }],
    });
  });

  it("resolves independent series X, Y, and bubble-size references", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    for (const [row, col, input] of [
      [0, 0, "Category"],
      [0, 1, "Base"],
      [1, 0, "A"],
      [1, 1, "1"],
      [2, 0, "B"],
      [2, 1, "2"],
      [0, 3, "X"],
      [1, 3, "10"],
      [2, 3, "20"],
      [0, 4, "Y"],
      [1, 4, "30"],
      [2, 4, "40"],
      [0, 5, "Size"],
      [1, 5, "5"],
      [2, 5, "8"],
    ] as const) {
      engine.setCellInput(sheetId, row, col, input);
    }
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 7 } },
      chart: {
        series: [{
          axisGroup: "secondary",
          bubbleSizeSource: {
            range: { start: { row: 1, col: 5 }, end: { row: 2, col: 5 } },
            sheetId,
          },
          chartType: "scatter",
          nameSource: { cell: { row: 0, col: 4 }, sheetId },
          valuesSource: {
            range: { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
            sheetId,
          },
          xValuesSource: {
            range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
            sheetId,
          },
        }],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
          sheetId,
        },
      },
    });

    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      mapping: {
        bubbleSizeCells: [[{ row: 1, col: 5 }, { row: 2, col: 5 }]],
        valueCells: [[{ row: 1, col: 4 }, { row: 2, col: 4 }]],
        xValueCells: [[{ row: 1, col: 3 }, { row: 2, col: 3 }]],
      },
      series: [{
        axisGroup: "secondary",
        bubbleSizes: [5, 8],
        chartType: "scatter",
        name: "Y",
        values: [30, 40],
        xValues: [10, 20],
      }],
    });
  });

  it("retains configured Scatter presentation identity when an earlier series is hidden", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    for (const [row, col, input] of [
      [0, 0, "Label"], [0, 1, "Y1"], [0, 2, "Y2"], [0, 3, "X1"], [0, 4, "X2"],
      [1, 0, "A"], [1, 1, "10"], [1, 2, "100"], [1, 3, "1"], [1, 4, "11"],
      [2, 0, "B"], [2, 1, "20"], [2, 2, "200"], [2, 3, "2"], [2, 4, "12"],
    ] as const) engine.setCellInput(sheetId, row, col, input);
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 6 } },
      chart: {
        dataOptions: { includeHiddenColumns: false },
        series: [{
          name: "First",
          sourceIndex: 0,
          xValuesSource: {
            range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
            sheetId,
          },
        }, {
          name: "Second",
          sourceIndex: 1,
          xValuesSource: {
            range: { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
            sheetId,
          },
        }],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
          sheetId,
        },
        type: "scatter",
      },
    });

    expect(engine.hideColumns(sheetId, 1)).toBe(true);
    expect(engine.getResolvedChartData(object!.id)?.series).toMatchObject([{
      name: "Second",
      presentationIndex: 1,
      sourceIndex: 1,
      values: [100, 200],
      xValues: [11, 12],
    }]);
  });

  it("retains explicit Line and Area presentation identity when an earlier range is hidden", () => {
    for (const type of ["line", "area"] as const) {
      const engine = createWorkbook();
      const sheetId = firstSheetId(engine);
      for (const [row, col, input] of [
        [0, 0, "Category"], [0, 1, "Hidden"], [0, 2, "Visible"], [0, 3, "Source"],
        [1, 0, "A"], [1, 1, "10"], [1, 2, "30"], [1, 3, "1"],
        [2, 0, "B"], [2, 1, "20"], [2, 2, "40"], [2, 3, "2"],
      ] as const) engine.setCellInput(sheetId, row, col, input);
      const object = engine.createChartSheetObject(sheetId, {
        anchor: { cell: { row: 5, col: 0 } },
        chart: {
          categorySource: {
            range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
            sheetId,
          },
          dataOptions: { includeHiddenColumns: false },
          series: [{
            name: "Hidden",
            valuesSource: {
              range: { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
              sheetId,
            },
          }, {
            name: "Visible",
            valuesSource: {
              range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
              sheetId,
            },
          }],
          source: {
            kind: "range",
            orientation: "columns",
            range: { start: { row: 0, col: 3 }, end: { row: 2, col: 3 } },
            sheetId,
          },
          type,
        },
      });
      expect(engine.hideColumns(sheetId, 1)).toBe(true);
      expect(engine.getResolvedChartData(object!.id)?.series).toMatchObject([{
        name: "Visible",
        presentationIndex: 1,
        values: [30, 40],
      }]);
    }
  });

  it("keeps explicit cross-sheet Scatter visibility local to each series", () => {
    const engine = createWorkbook();
    const firstId = firstSheetId(engine);
    const secondId = engine.addSheet();
    for (const [row, col, input] of [
      [5, 0, "Label"], [5, 1, "Base"],
      [6, 0, "A"], [6, 1, "1"],
      [7, 0, "B"], [7, 1, "2"],
      [8, 0, "C"], [8, 1, "3"],
      [0, 0, "10"], [1, 0, "20"], [2, 0, "30"],
      [0, 1, "1"], [1, 1, "2"], [2, 1, "3"],
    ] as const) engine.setCellInput(firstId, row, col, input);
    for (const [row, col, input] of [
      [0, 0, "100"], [1, 0, "200"], [2, 0, "300"],
      [0, 1, "11"], [1, 1, "12"], [2, 1, "13"],
    ] as const) engine.setCellInput(secondId, row, col, input);
    const reference = (sheetId: string, col: number) => ({
      range: { start: { row: 0, col }, end: { row: 2, col } },
      sheetId,
    });
    const object = engine.createChartSheetObject(firstId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: {
        dataOptions: { includeHiddenRows: false },
        series: [{
          name: "First",
          valuesSource: reference(firstId, 0),
          xValuesSource: reference(firstId, 1),
        }, {
          name: "Second",
          valuesSource: reference(secondId, 0),
          xValuesSource: reference(secondId, 1),
        }],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 5, col: 0 }, end: { row: 8, col: 1 } },
          sheetId: firstId,
        },
        type: "scatter",
      },
    });

    // The base range is only a chart-source placeholder once both Scatter
    // roles are explicit. Its hidden row must not mask either role pair.
    expect(engine.hideRows(firstId, 7)).toBe(true);
    expect(engine.getResolvedChartData(object!.id)?.series).toMatchObject([
      { name: "First", pointIndexes: [0, 1, 2], values: [10, 20, 30] },
      { name: "Second", pointIndexes: [0, 1, 2], values: [100, 200, 300] },
    ]);
    expect(engine.showRows(firstId, 7)).toBe(true);

    expect(engine.hideRows(firstId, 1)).toBe(true);
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["A", "B", "C"],
      series: [
        { name: "First", pointIndexes: [0, 2], values: [10, 30], xValues: [1, 3] },
        {
          name: "Second",
          pointIndexes: [0, 1, 2],
          values: [100, 200, 300],
          xValues: [11, 12, 13],
        },
      ],
    });
  });

  it("aligns differently sized explicit Scatter roles by logical position", () => {
    for (const orientation of ["vertical", "horizontal"] as const) {
      const engine = createWorkbook();
      const sourceId = firstSheetId(engine);
      const ySheetId = engine.addSheet();
      const xSheetId = engine.addSheet();
      for (const [row, col, input] of [
        [5, 0, "Label"], [5, 1, "Base"],
        [6, 0, "A"], [6, 1, "1"],
        [7, 0, "B"], [7, 1, "2"],
        [8, 0, "C"], [8, 1, "3"],
      ] as const) engine.setCellInput(sourceId, row, col, input);

      const range = (
        sheetId: string,
        logicalLength: number,
      ) => ({
        range: orientation === "vertical"
          ? { start: { row: 0, col: 0 }, end: { row: logicalLength - 1, col: 0 } }
          : { start: { row: 0, col: 0 }, end: { row: 0, col: logicalLength - 1 } },
        sheetId,
      });
      [10, 20, 30].forEach((value, index) => {
        engine.setCellInput(
          ySheetId,
          orientation === "vertical" ? index : 0,
          orientation === "vertical" ? 0 : index,
          `${value}`,
        );
      });
      [100, 200].forEach((value, index) => {
        engine.setCellInput(
          xSheetId,
          orientation === "vertical" ? index : 0,
          orientation === "vertical" ? 0 : index,
          `${value}`,
        );
      });
      const object = engine.createChartSheetObject(sourceId, {
        anchor: { cell: { row: 0, col: 5 } },
        chart: {
          dataOptions: {
            includeHiddenColumns: false,
            includeHiddenRows: false,
          },
          series: [{
            name: "Aligned",
            valuesSource: range(ySheetId, 3),
            xValuesSource: range(xSheetId, 2),
          }],
          source: {
            kind: "range",
            orientation: "columns",
            range: { start: { row: 5, col: 0 }, end: { row: 8, col: 1 } },
            sheetId: sourceId,
          },
          type: "scatter",
        },
      });
      if (orientation === "vertical") {
        expect(engine.hideRows(xSheetId, 0)).toBe(true);
      } else {
        expect(engine.hideColumns(xSheetId, 0)).toBe(true);
      }

      expect(engine.getResolvedChartData(object!.id)?.series).toMatchObject([{
        name: "Aligned",
        pointIndexes: [1],
        values: [20],
        xValues: [200],
      }]);
    }
  });

  it("keeps offset explicit Bubble ranges aligned when hidden or filtered rows are omitted", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    for (const [row, col, input] of [
      [0, 0, "Bank"],
      [0, 1, "Base"],
      [0, 4, "Y"],
      [1, 0, "BP"],
      [1, 1, "1"],
      [1, 4, "100"],
      [2, 0, "AWB"],
      [2, 1, "2"],
      [2, 4, "200"],
      [3, 0, "Deel"],
      [3, 1, "3"],
      [3, 4, "300"],
      [4, 3, "X"],
      [5, 3, "10"],
      [6, 3, "20"],
      [7, 3, "30"],
      [8, 5, "Size"],
      [9, 5, "0.25"],
      [10, 5, "0.5"],
      [11, 5, "0.75"],
    ] as const) {
      engine.setCellInput(sheetId, row, col, input);
    }
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 7 } },
      chart: {
        categorySource: {
          range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
          sheetId,
        },
        dataOptions: { includeHiddenRows: false },
        series: [{
          bubbleSizeSource: {
            range: { start: { row: 9, col: 5 }, end: { row: 11, col: 5 } },
            sheetId,
          },
          valuesSource: {
            range: { start: { row: 1, col: 4 }, end: { row: 3, col: 4 } },
            sheetId,
          },
          xValuesSource: {
            range: { start: { row: 5, col: 3 }, end: { row: 7, col: 3 } },
            sheetId,
          },
        }],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
          sheetId,
        },
        type: "bubble",
      },
    });

    expect(engine.hideRows(sheetId, 2)).toBe(true);
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["BP", "Deel"],
      series: [{
        bubbleSizeCells: [{ row: 9, col: 5 }, { row: 11, col: 5 }],
        bubbleSizes: [0.25, 0.75],
        valueCells: [{ row: 1, col: 4 }, { row: 3, col: 4 }],
        values: [100, 300],
        xValueCells: [{ row: 5, col: 3 }, { row: 7, col: 3 }],
        xValues: [10, 30],
      }],
    });

    expect(engine.showRows(sheetId, 2)).toBe(true);
    expect(engine.applyRangeFilter(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 3, col: 5 },
      },
      { 0: { type: "oneOf", values: ["BP", "Deel"] } },
    )).toBe(true);
    expect(engine.updateChartSpec(object!.id, {
      dataOptions: { includeFilteredRows: false },
    })).not.toBeNull();
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["BP", "Deel"],
      series: [{
        bubbleSizeCells: [{ row: 9, col: 5 }, { row: 11, col: 5 }],
        bubbleSizes: [0.25, 0.75],
        valueCells: [{ row: 1, col: 4 }, { row: 3, col: 4 }],
        values: [100, 300],
        xValueCells: [{ row: 5, col: 3 }, { row: 7, col: 3 }],
        xValues: [10, 30],
      }],
    });

    expect(engine.clearRangeFilters(sheetId)).toBe(true);
    expect(engine.updateChartSpec(object!.id, {
      dataOptions: {
        includeFilteredRows: false,
        includeHiddenRows: false,
      },
    })).not.toBeNull();
    expect(engine.hideRows(sheetId, 6)).toBe(true);
    expect(engine.hideRows(sheetId, 11)).toBe(true);
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["BP"],
      series: [{
        bubbleSizeCells: [{ row: 9, col: 5 }],
        bubbleSizes: [0.25],
        valueCells: [{ row: 1, col: 4 }],
        values: [100],
        xValueCells: [{ row: 5, col: 3 }],
        xValues: [10],
      }],
    });
  });

  it("infers one Bubble series from label, X, Y, and size columns", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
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
    ] as const) {
      engine.setCellInput(sheetId, row, col, input);
    }
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 6 } },
      chart: {
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 3 } },
          sheetId,
        },
        type: "bubble",
      },
    });

    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["BP", "AWB"],
      mapping: {
        bubbleSizeCells: [[{ row: 1, col: 3 }, { row: 2, col: 3 }]],
        valueCells: [[{ row: 1, col: 2 }, { row: 2, col: 2 }]],
        xValueCells: [[{ row: 1, col: 1 }, { row: 2, col: 1 }]],
      },
      series: [{
        bubbleSizes: [200, 400],
        name: "Cost",
        sourceIndex: 1,
        values: [167000, 267000],
        xValues: [200000, 300000],
      }],
    });

    expect(engine.updateChartSpec(object!.id, { type: "column" })?.chart?.series)
      .toBeUndefined();
    expect(engine.getResolvedChartData(object!.id)?.series.map((series) => series.name))
      .toEqual(["Balance", "Cost", "Unique"]);
  });

  it("infers one Bubble series from transposed label, X, Y, and size rows", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    for (const [row, col, input] of [
      [0, 1, "BP"],
      [0, 2, "AWB"],
      [0, 3, "Deel"],
      [1, 0, "Balance"],
      [1, 1, "200000"],
      [1, 2, "300000"],
      [1, 3, "262500"],
      [2, 0, "Cost"],
      [2, 1, "167000"],
      [2, 2, "267000"],
      [2, 3, "229500"],
      [3, 0, "Unique"],
      [3, 1, "200"],
      [3, 2, "400"],
      [3, 3, "556"],
    ] as const) {
      engine.setCellInput(sheetId, row, col, input);
    }
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 6 } },
      chart: {
        dataOptions: { includeHiddenColumns: false },
        source: {
          kind: "range",
          orientation: "rows",
          range: { start: { row: 0, col: 0 }, end: { row: 3, col: 3 } },
          sheetId,
        },
        type: "bubble",
      },
    });

    expect(engine.hideColumns(sheetId, 2)).toBe(true);
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["BP", "Deel"],
      mapping: {
        bubbleSizeCells: [[{ row: 3, col: 1 }, { row: 3, col: 3 }]],
        valueCells: [[{ row: 2, col: 1 }, { row: 2, col: 3 }]],
        xValueCells: [[{ row: 1, col: 1 }, { row: 1, col: 3 }]],
      },
      series: [{
        bubbleSizes: [200, 556],
        name: "Cost",
        sourceIndex: 1,
        values: [167000, 229500],
        xValues: [200000, 262500],
      }],
    });
  });

  it("keeps inferred Bubble roles aligned across hidden and filtered row gaps", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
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
      engine.setCellInput(sheetId, row, col, input);
    }
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 6 } },
      chart: {
        dataOptions: { includeHiddenRows: false },
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 3, col: 3 } },
          sheetId,
        },
        type: "bubble",
      },
    });

    expect(engine.hideRows(sheetId, 2)).toBe(true);
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["BP", "Deel"],
      series: [{
        bubbleSizeCells: [{ row: 1, col: 3 }, { row: 3, col: 3 }],
        bubbleSizes: [200, 556],
        valueCells: [{ row: 1, col: 2 }, { row: 3, col: 2 }],
        values: [167000, 229500],
        xValueCells: [{ row: 1, col: 1 }, { row: 3, col: 1 }],
        xValues: [200000, 262500],
      }],
    });

    expect(engine.showRows(sheetId, 2)).toBe(true);
    expect(engine.applyRangeFilter(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 3, col: 3 },
      },
      { 0: { type: "oneOf", values: ["BP", "Deel"] } },
    )).toBe(true);
    expect(engine.updateChartSpec(object!.id, {
      dataOptions: { includeFilteredRows: false },
    })).not.toBeNull();
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["BP", "Deel"],
      series: [{
        bubbleSizeCells: [{ row: 1, col: 3 }, { row: 3, col: 3 }],
        bubbleSizes: [200, 556],
        valueCells: [{ row: 1, col: 2 }, { row: 3, col: 2 }],
        values: [167000, 229500],
        xValueCells: [{ row: 1, col: 1 }, { row: 3, col: 1 }],
        xValues: [200000, 262500],
      }],
    });
  });

  it("keeps implicit Bubble roles durable across hidden headers, labels, and offset categories", () => {
    const createBubbleWorkbook = (withOffsetCategories = false) => {
      const engine = createWorkbook();
      const sheetId = firstSheetId(engine);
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
        engine.setCellInput(sheetId, row, col, input);
      }
      const object = engine.createChartSheetObject(sheetId, {
        anchor: { cell: { row: 0, col: 6 } },
        chart: {
          dataOptions: {
            includeHiddenColumns: false,
            includeHiddenRows: false,
          },
          source: {
            kind: "range",
            orientation: "columns",
            range: { start: { row: 0, col: 0 }, end: { row: 3, col: 3 } },
            sheetId,
          },
          type: "bubble",
          ...(withOffsetCategories
            ? {
                categorySource: {
                  sheetId,
                  range: { start: { row: 5, col: 5 }, end: { row: 7, col: 5 } },
                },
              }
            : {}),
        },
      });
      return { engine, objectId: object!.id, sheetId };
    };

    const hiddenHeader = createBubbleWorkbook();
    expect(hiddenHeader.engine.hideRows(hiddenHeader.sheetId, 0)).toBe(true);
    expect(hiddenHeader.engine.getResolvedChartData(hiddenHeader.objectId)).toMatchObject({
      categories: ["BP", "AWB", "Deel"],
      series: [{
        bubbleSizes: [200, 400, 556],
        name: "Cost",
        sourceIndex: 1,
        values: [167000, 267000, 229500],
        xValues: [200000, 300000, 262500],
      }],
    });

    const hiddenLabels = createBubbleWorkbook();
    expect(hiddenLabels.engine.hideColumns(hiddenLabels.sheetId, 0)).toBe(true);
    expect(hiddenLabels.engine.getResolvedChartData(hiddenLabels.objectId)).toMatchObject({
      categories: ["BP", "AWB", "Deel"],
      series: [{
        bubbleSizes: [200, 400, 556],
        name: "Cost",
        sourceIndex: 1,
        values: [167000, 267000, 229500],
        xValues: [200000, 300000, 262500],
      }],
    });

    const offsetCategories = createBubbleWorkbook(true);
    for (const [row, input] of [[5, "Alpha"], [6, "Beta"], [7, "Gamma"]] as const) {
      offsetCategories.engine.setCellInput(offsetCategories.sheetId, row, 5, input);
    }
    expect(offsetCategories.engine.hideRows(offsetCategories.sheetId, 2)).toBe(true);
    expect(offsetCategories.engine.getResolvedChartData(offsetCategories.objectId)).toMatchObject({
      categories: ["Alpha", "Gamma"],
      series: [{
        bubbleSizes: [200, 556],
        values: [167000, 229500],
        xValues: [200000, 262500],
      }],
    });
  });

  it("can omit manually hidden rows from chart source resolution", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    for (const [row, col, input] of [
      [0, 0, "Month"],
      [0, 1, "Revenue"],
      [1, 0, "Jan"],
      [1, 1, "10"],
      [2, 0, "Feb"],
      [2, 1, "15"],
    ] as const) {
      engine.setCellInput(sheetId, row, col, input);
    }
    expect(engine.hideRows(sheetId, 2)).toBe(true);
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 4 } },
      chart: {
        dataOptions: { includeHiddenRows: false },
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
          sheetId,
        },
      },
    });

    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["Jan"],
      categoryIndexes: [0],
      series: [{ values: [10] }],
    });
  });

  it("retains logical category indexes across hidden and filtered middle rows", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    for (const [row, col, input] of [
      [0, 0, "Category"], [0, 1, "Sales"],
      [1, 0, "A"], [1, 1, "10"],
      [2, 0, "B"], [2, 1, "20"],
      [3, 0, "C"], [3, 1, "30"],
    ] as const) engine.setCellInput(sheetId, row, col, input);
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 4 } },
      chart: {
        dataOptions: {
          includeFilteredRows: false,
          includeHiddenRows: false,
        },
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
          sheetId,
        },
        type: "pie",
      },
    });

    expect(engine.hideRows(sheetId, 2)).toBe(true);
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["A", "C"],
      categoryIndexes: [0, 2],
      series: [{ values: [10, 30] }],
    });

    expect(engine.showRows(sheetId, 2)).toBe(true);
    expect(engine.setFilteredRows(sheetId, [2])).toBe(true);
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["A", "C"],
      categoryIndexes: [0, 2],
      series: [{ values: [10, 30] }],
    });
  });

  it("resolves chart data mapping for duplicate, blank, and single-axis ranges", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Month");
    engine.setCellInput(sheetId, 0, 1, "Sales");
    engine.setCellInput(sheetId, 0, 2, "Sales");
    engine.setCellInput(sheetId, 2, 0, "Feb");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 1, 2, "not a number");
    engine.setCellInput(sheetId, 2, 1, "15");
    engine.setCellInput(sheetId, 2, 2, "6");

    const duplicateHeaders = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 4 } },
      chart: {
        source: {
          kind: "range",
          sheetId,
          range: {
            start: { row: 0, col: 0 },
            end: { row: 2, col: 2 },
          },
          orientation: "columns",
        },
      },
    });
    const duplicateData = engine.getResolvedChartData(duplicateHeaders!.id);
    expect(duplicateData).toMatchObject({
      categories: ["1", "Feb"],
      categoryLabels: [
        { cell: { row: 1, col: 0 }, fallback: "1", kind: "fallback", text: "1" },
        { cell: { row: 2, col: 0 }, fallback: "2", kind: "cell", rawText: "Feb", text: "Feb" },
      ],
      mapping: {
        hasCategoryLabels: true,
        hasSeriesLabels: true,
        seriesLabels: [
          { cell: { row: 0, col: 1 }, kind: "cell", rawText: "Sales", text: "Sales" },
          { cell: { row: 0, col: 2 }, kind: "cell", rawText: "Sales", text: "Sales 2" },
        ],
        valueCells: [
          [{ row: 1, col: 1 }, { row: 2, col: 1 }],
          [{ row: 1, col: 2 }, { row: 2, col: 2 }],
        ],
        valueRange: {
          start: { row: 1, col: 1 },
          end: { row: 2, col: 2 },
        },
      },
      series: [
        { name: "Sales", values: [10, 15] },
        { name: "Sales 2", values: [null, 6] },
      ],
    });

    engine.setCellInput(sheetId, 4, 0, "Revenue");
    engine.setCellInput(sheetId, 5, 0, "10");
    engine.setCellInput(sheetId, 6, 0, "20");
    const singleColumn = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 4, col: 2 } },
      chart: {
        source: {
          kind: "range",
          sheetId,
          range: {
            start: { row: 4, col: 0 },
            end: { row: 6, col: 0 },
          },
          orientation: "columns",
        },
      },
    });
    expect(engine.getResolvedChartData(singleColumn!.id)).toMatchObject({
      categories: ["1", "2"],
      mapping: {
        hasCategoryLabels: false,
        hasSeriesLabels: true,
        valueRange: {
          start: { row: 5, col: 0 },
          end: { row: 6, col: 0 },
        },
      },
      series: [
        { name: "Revenue", values: [10, 20] },
      ],
    });

    engine.setCellInput(sheetId, 8, 0, "Row Series");
    engine.setCellInput(sheetId, 8, 1, "7");
    engine.setCellInput(sheetId, 8, 2, "9");
    const singleRow = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 8, col: 4 } },
      chart: {
        source: {
          kind: "range",
          sheetId,
          range: {
            start: { row: 8, col: 0 },
            end: { row: 8, col: 2 },
          },
          orientation: "rows",
        },
      },
    });
    expect(engine.getResolvedChartData(singleRow!.id)).toMatchObject({
      categories: ["1", "2"],
      mapping: {
        hasCategoryLabels: false,
        hasSeriesLabels: true,
        orientation: "rows",
        valueRange: {
          start: { row: 8, col: 1 },
          end: { row: 8, col: 2 },
        },
      },
      series: [
        { name: "Row Series", values: [7, 9] },
      ],
    });
  });

  it("applies ordered series descriptors and live category ranges", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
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
      [1, 3, "North"],
      [2, 3, "South"],
      [0, 4, "Forecast"],
      [1, 4, "12"],
      [2, 4, "18"],
    ] as const) {
      engine.setCellInput(sheetId, row, col, input);
    }
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 4 } },
      chart: {
        categorySource: {
          range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
          sheetId,
        },
        series: [
          { color: "#EA4335", name: "Expenses", sourceIndex: 1 },
          { color: "#4285F4", name: "Sales", sourceIndex: 0 },
          {
            color: "#7E57C2",
            nameSource: { cell: { row: 0, col: 4 }, sheetId },
            valuesSource: {
              range: { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
              sheetId,
            },
          },
        ],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
          sheetId,
        },
      },
    });

    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["North", "South"],
      series: [
        { color: "#ea4335", name: "Expenses", sourceIndex: 1, values: [4, 6] },
        { color: "#4285f4", name: "Sales", sourceIndex: 0, values: [10, 15] },
        { color: "#7e57c2", name: "Forecast", values: [12, 18] },
      ],
    });

    engine.setCellInput(sheetId, 2, 3, "West");
    engine.setCellInput(sheetId, 0, 4, "Plan");
    engine.setCellInput(sheetId, 2, 4, "20");
    expect(engine.getResolvedChartData(object!.id)?.categories).toEqual(["North", "West"]);
    expect(engine.getResolvedChartData(object!.id)?.series[2]).toMatchObject({
      name: "Plan",
      values: [12, 20],
    });
  });

  it("keeps multiple series aligned with categories when an offset row is hidden", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    for (const [row, col, input] of [
      [0, 0, "Month"],
      [0, 1, "Actual"],
      [1, 0, "Jan"],
      [1, 1, "10"],
      [2, 0, "Feb"],
      [2, 1, "15"],
      [3, 0, "Mar"],
      [3, 1, "20"],
      [4, 3, "Forecast"],
      [5, 3, "12"],
      [6, 3, "18"],
      [7, 3, "25"],
    ] as const) {
      engine.setCellInput(sheetId, row, col, input);
    }
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: {
        dataOptions: { includeHiddenRows: false },
        series: [
          { sourceIndex: 0 },
          {
            nameSource: { cell: { row: 4, col: 3 }, sheetId },
            valuesSource: {
              range: { start: { row: 5, col: 3 }, end: { row: 7, col: 3 } },
              sheetId,
            },
          },
        ],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
          sheetId,
        },
      },
    });

    expect(engine.hideRows(sheetId, 6)).toBe(true);
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["Jan", "Mar"],
      series: [
        {
          name: "Actual",
          valueCells: [{ row: 1, col: 1 }, { row: 3, col: 1 }],
          values: [10, 20],
        },
        {
          name: "Forecast",
          valueCells: [{ row: 5, col: 3 }, { row: 7, col: 3 }],
          values: [12, 25],
        },
      ],
    });

    expect(engine.showRows(sheetId, 6)).toBe(true);
    expect(engine.applyRangeFilter(
      sheetId,
      {
        topLeft: { row: 4, col: 3 },
        bottomRight: { row: 7, col: 3 },
      },
      { 3: { type: "oneOf", values: ["12", "25"] } },
    )).toBe(true);
    expect(engine.updateChartSpec(object!.id, {
      dataOptions: {
        includeFilteredRows: false,
        includeHiddenRows: false,
      },
    })).not.toBeNull();
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["Jan", "Mar"],
      series: [
        { values: [10, 20] },
        { values: [12, 25] },
      ],
    });
  });

  it.each(["vertical", "horizontal"] as const)(
    "resolves source-less explicit Pie data at the %s full-sheet edge",
    (orientation) => {
      const engine = new SpreadsheetEngine({ cols: 3, persistence: null, rows: 3 });
      const chartSheetId = firstSheetId(engine);
      const valueSheetId = engine.addSheet();
      const horizontal = orientation === "horizontal";
      for (let index = 0; index < 3; index += 1) {
        engine.setCellInput(
          chartSheetId,
          horizontal ? 2 : index,
          horizontal ? index : 0,
          ["A", "B", "C"][index]!,
        );
        engine.setCellInput(
          valueSheetId,
          horizontal ? 2 : index,
          horizontal ? index : 2,
          String((index + 1) * 10),
        );
      }
      const categorySource = {
        range: horizontal
          ? { start: { row: 2, col: 0 }, end: { row: 2, col: 2 } }
          : { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } },
        sheetId: chartSheetId,
      };
      const valuesSource = {
        range: horizontal
          ? { start: { row: 2, col: 0 }, end: { row: 2, col: 2 } }
          : { start: { row: 0, col: 2 }, end: { row: 2, col: 2 } },
        sheetId: valueSheetId,
      };
      const object = engine.createChartSheetObject(chartSheetId, {
        anchor: { cell: { row: 0, col: 1 } },
        chart: {
          categorySource,
          dataOptions: {
            includeFilteredRows: false,
            includeHiddenColumns: false,
            includeHiddenRows: false,
          },
          series: [{ name: "Edge", valuesSource }],
          type: "pie",
        },
      });

      expect(engine.getSheetObject(object!.id)?.chart?.source).toBeUndefined();
      expect(engine.getResolvedChartData(object!.id)).toMatchObject({
        categories: ["A", "B", "C"],
        categoryIndexes: [0, 1, 2],
        series: [{ name: "Edge", values: [10, 20, 30] }],
        source: {
          kind: "range",
          orientation: horizontal ? "rows" : "columns",
          range: valuesSource.range,
          sheetId: valueSheetId,
        },
      });

      if (!horizontal) {
        expect(engine.setFilteredRows(chartSheetId, [0, 1, 2])).toBe(true);
        expect(engine.getResolvedChartData(object!.id)).toMatchObject({
          categories: [],
          categoryIndexes: [],
          categoryLabels: [],
          series: [{ name: "Edge", values: [] }],
        });
      }
    },
  );

  it("keeps source-less cross-sheet Bubble visibility masks local to each series", () => {
    const engine = createWorkbook();
    const firstSheetId = engine.getState().sheetOrder[0]!;
    const secondSheetId = engine.addSheet();
    for (const [row, x, y, size] of [
      [0, "1", "10", "100"],
      [1, "2", "20", "200"],
      [2, "3", "30", "300"],
    ] as const) {
      engine.setCellInput(firstSheetId, row, 0, x);
      engine.setCellInput(firstSheetId, row, 1, y);
      engine.setCellInput(firstSheetId, row, 2, size);
      engine.setCellInput(secondSheetId, row, 0, x);
      engine.setCellInput(secondSheetId, row, 1, y);
      engine.setCellInput(secondSheetId, row, 2, size);
    }
    const createSeries = (sheetId: string, name: string) => ({
      bubbleSizeSource: {
        range: { start: { row: 0, col: 2 }, end: { row: 2, col: 2 } },
        sheetId,
      },
      name,
      valuesSource: {
        range: { start: { row: 0, col: 1 }, end: { row: 2, col: 1 } },
        sheetId,
      },
      xValuesSource: {
        range: { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } },
        sheetId,
      },
    });
    const object = engine.createChartSheetObject(firstSheetId, {
      anchor: { cell: { row: 0, col: 4 } },
      chart: {
        dataOptions: { includeHiddenRows: false },
        series: [
          createSeries(firstSheetId, "First"),
          createSeries(secondSheetId, "Second"),
        ],
        type: "bubble",
      },
    });

    expect(engine.hideRows(firstSheetId, 1)).toBe(true);
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      series: [
        {
          bubbleSizes: [100, 300],
          name: "First",
          values: [10, 30],
          xValues: [1, 3],
        },
        {
          bubbleSizes: [100, 200, 300],
          name: "Second",
          values: [10, 20, 30],
          xValues: [1, 2, 3],
        },
      ],
    });

    expect(engine.hideRows(firstSheetId, 0)).toBe(true);
    expect(engine.hideRows(firstSheetId, 2)).toBe(true);
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      series: [{
        bubbleSizes: [100, 200, 300],
        name: "Second",
        values: [10, 20, 30],
        xValues: [1, 2, 3],
      }],
    });
  });

  it("aligns mismatched Bubble role lengths by logical point visibility", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    for (const [row, col, input] of [
      [0, 1, "10"],
      [1, 1, "20"],
      [2, 1, "30"],
      [4, 0, "1"],
      [5, 0, "2"],
      [8, 2, "100"],
      [9, 2, "200"],
      [10, 2, "300"],
    ] as const) {
      engine.setCellInput(sheetId, row, col, input);
    }
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 4 } },
      chart: {
        dataOptions: { includeHiddenRows: false },
        series: [{
          bubbleSizeSource: {
            range: { start: { row: 8, col: 2 }, end: { row: 10, col: 2 } },
            sheetId,
          },
          valuesSource: {
            range: { start: { row: 0, col: 1 }, end: { row: 2, col: 1 } },
            sheetId,
          },
          xValuesSource: {
            range: { start: { row: 4, col: 0 }, end: { row: 5, col: 0 } },
            sheetId,
          },
        }],
        type: "bubble",
      },
    });

    expect(engine.hideRows(sheetId, 4)).toBe(true);
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      series: [{
        bubbleSizeCells: [{ row: 9, col: 2 }],
        bubbleSizes: [200],
        valueCells: [{ row: 1, col: 1 }],
        values: [20],
        xValueCells: [{ row: 5, col: 0 }],
        xValues: [2],
      }],
    });
  });

  it("does not let an omitted series filter visible series", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    for (const [row, col, input] of [
      [0, 0, "Category"],
      [1, 0, "A"],
      [2, 0, "B"],
      [3, 0, "C"],
      [0, 1, "S1 X"],
      [1, 1, "10"],
      [2, 1, "20"],
      [3, 1, "30"],
      [0, 2, "S1 Y"],
      [1, 2, "100"],
      [2, 2, "200"],
      [3, 2, "300"],
      [0, 3, "S1 Size"],
      [1, 3, "1"],
      [2, 3, "2"],
      [3, 3, "3"],
      [0, 4, "S2 X"],
      [1, 4, "40"],
      [2, 4, "50"],
      [3, 4, "60"],
      [0, 5, "S2 Y"],
      [1, 5, "400"],
      [2, 5, "500"],
      [3, 5, "600"],
      [0, 6, "S2 Size"],
      [1, 6, "4"],
      [2, 6, "5"],
      [3, 6, "6"],
      [4, 7, "S1 Offset X"],
      [5, 7, "10"],
      [6, 7, "20"],
      [7, 7, "30"],
    ] as const) {
      engine.setCellInput(sheetId, row, col, input);
    }
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 8 } },
      chart: {
        categorySource: {
          range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
          sheetId,
        },
        dataOptions: {
          includeHiddenColumns: false,
          includeHiddenRows: false,
        },
        series: [
          {
            bubbleSizeSource: {
              range: { start: { row: 1, col: 3 }, end: { row: 3, col: 3 } },
              sheetId,
            },
            name: "S1",
            valuesSource: {
              range: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
              sheetId,
            },
            xValuesSource: {
              range: { start: { row: 5, col: 7 }, end: { row: 7, col: 7 } },
              sheetId,
            },
          },
          {
            bubbleSizeSource: {
              range: { start: { row: 1, col: 6 }, end: { row: 3, col: 6 } },
              sheetId,
            },
            name: "S2",
            valuesSource: {
              range: { start: { row: 1, col: 5 }, end: { row: 3, col: 5 } },
              sheetId,
            },
            xValuesSource: {
              range: { start: { row: 1, col: 4 }, end: { row: 3, col: 4 } },
              sheetId,
            },
          },
        ],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
          sheetId,
        },
        type: "bubble",
      },
    });

    expect(engine.hideColumns(sheetId, 2)).toBe(true);
    expect(engine.hideRows(sheetId, 6)).toBe(true);
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["A", "B", "C"],
      series: [{
        bubbleSizes: [4, 5, 6],
        name: "S2",
        values: [400, 500, 600],
        xValues: [40, 50, 60],
      }],
    });
  });

  it("does not let an unresolved source-index series filter valid series", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    for (const [row, col, input] of [
      [0, 0, "Category"],
      [1, 0, "A"],
      [2, 0, "B"],
      [3, 0, "C"],
      [0, 1, "S1 Y"],
      [1, 1, "100"],
      [2, 1, "200"],
      [3, 1, "300"],
      [0, 2, "S2 Y"],
      [1, 2, "400"],
      [2, 2, "500"],
      [3, 2, "600"],
      [0, 3, "S1 X"],
      [1, 3, "10"],
      [2, 3, "20"],
      [3, 3, "30"],
      [0, 4, "S1 Size"],
      [1, 4, "1"],
      [2, 4, "2"],
      [3, 4, "3"],
      [4, 5, "S2 Offset X"],
      [5, 5, "40"],
      [6, 5, "50"],
      [7, 5, "60"],
      [4, 6, "S2 Offset Size"],
      [5, 6, "4"],
      [6, 6, "5"],
      [7, 6, "6"],
    ] as const) {
      engine.setCellInput(sheetId, row, col, input);
    }
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 8 } },
      chart: {
        categorySource: {
          range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
          sheetId,
        },
        dataOptions: { includeHiddenRows: false },
        series: [
          {
            bubbleSizeSource: {
              range: { start: { row: 1, col: 4 }, end: { row: 3, col: 4 } },
              sheetId,
            },
            name: "S1",
            sourceIndex: 0,
            xValuesSource: {
              range: { start: { row: 1, col: 3 }, end: { row: 3, col: 3 } },
              sheetId,
            },
          },
          {
            bubbleSizeSource: {
              range: { start: { row: 5, col: 6 }, end: { row: 7, col: 6 } },
              sheetId,
            },
            name: "S2",
            sourceIndex: 1,
            xValuesSource: {
              range: { start: { row: 5, col: 5 }, end: { row: 7, col: 5 } },
              sheetId,
            },
          },
        ],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
          sheetId,
        },
        type: "bubble",
      },
    });

    expect(engine.updateChartSource(object!.id, {
      kind: "range",
      orientation: "columns",
      range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
      sheetId,
    })).not.toBeNull();
    expect(engine.hideRows(sheetId, 6)).toBe(true);
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["A", "B", "C"],
      series: [{
        bubbleSizes: [1, 2, 3],
        name: "S1",
        values: [100, 200, 300],
        xValues: [10, 20, 30],
      }],
    });
  });

  it("pads and truncates chart category and series overrides of mismatched length", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    for (const [row, col, input] of [
      [0, 0, "Month"],
      [0, 1, "Revenue"],
      [1, 0, "Jan"],
      [1, 1, "10"],
      [2, 0, "Feb"],
      [2, 1, "15"],
      [3, 0, "Mar"],
      [3, 1, "20"],
      [1, 3, "North"],
      [1, 4, "12"],
      [2, 4, "18"],
      [3, 4, "25"],
      [4, 4, "31"],
    ] as const) {
      engine.setCellInput(sheetId, row, col, input);
    }

    // Category override shorter than the category count is padded with
    // fallback labels; a longer independent series is truncated at render time.
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 6 } },
      chart: {
        categorySource: {
          range: { start: { row: 1, col: 3 }, end: { row: 1, col: 3 } },
          sheetId,
        },
        series: [
          { sourceIndex: 0 },
          {
            valuesSource: {
              range: { start: { row: 1, col: 4 }, end: { row: 4, col: 4 } },
              sheetId,
            },
          },
        ],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
          sheetId,
        },
      },
    });

    const data = engine.getResolvedChartData(object!.id);
    expect(data?.categories).toEqual(["North", "2", "3"]);
    expect(data?.series[0]?.values).toEqual([10, 15, 20]);
    expect(data?.series[1]?.values).toEqual([12, 18, 25, 31]);

    // A category override longer than the category count is truncated.
    engine.updateChartSpec(object!.id, {
      categorySource: {
        range: { start: { row: 1, col: 4 }, end: { row: 4, col: 4 } },
        sheetId,
      },
    });
    expect(engine.getResolvedChartData(object!.id)?.categories).toEqual(["12", "18", "25"]);
  });

  it("moves chart sheet object anchors through structural edits", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 4, col: 4 } },
    });

    expect(engine.insertRows(sheetId, 2, 2)).toBe(true);
    expect(engine.getSheetObject(object!.id)?.anchor.cell).toEqual({ row: 6, col: 4 });

    expect(engine.deleteColumns(sheetId, 1, 2)).toBe(true);
    expect(engine.getSheetObject(object!.id)?.anchor.cell).toEqual({ row: 6, col: 2 });

    expect(engine.deleteRows(sheetId, 6)).toBe(true);
    expect(engine.getSheetObject(object!.id)).toBeUndefined();
  });

  it("moves range-backed chart sources through structural edits", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 4 } },
      chart: {
        source: {
          kind: "range",
          sheetId,
          range: {
            start: { row: 1, col: 1 },
            end: { row: 3, col: 2 },
          },
          orientation: "columns",
        },
      },
    });

    expect(engine.insertRows(sheetId, 0)).toBe(true);
    expect(engine.getSheetObject(object!.id)?.chart?.source).toMatchObject({
      range: {
        start: { row: 2, col: 1 },
        end: { row: 4, col: 2 },
      },
    });

    expect(engine.deleteColumns(sheetId, 1)).toBe(true);
    expect(engine.getSheetObject(object!.id)?.chart?.source).toMatchObject({
      range: {
        start: { row: 2, col: 1 },
        end: { row: 4, col: 1 },
      },
    });

    expect(engine.deleteColumns(sheetId, 1)).toBe(true);
    expect(engine.getSheetObject(object!.id)?.chart?.source).toBeUndefined();
    expect(engine.getSheetObject(object!.id)?.chart?.categorySource).toBeUndefined();
    expect(engine.getResolvedChartData(object!.id)).toBeNull();
  });

  it("moves chart category ranges when their source sheet changes structurally", () => {
    const engine = createWorkbook();
    const sourceSheetId = firstSheetId(engine);
    const chartSheetId = engine.addSheet();
    const object = engine.createChartSheetObject(chartSheetId, {
      anchor: { cell: { row: 2, col: 2 } },
      chart: {
        categorySource: {
          range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
          sheetId: sourceSheetId,
        },
        series: [{
          nameSource: { cell: { row: 0, col: 4 }, sheetId: sourceSheetId },
          valuesSource: {
            range: { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
            sheetId: sourceSheetId,
          },
        }],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
          sheetId: sourceSheetId,
        },
      },
    });

    expect(engine.insertRows(sourceSheetId, 0)).toBe(true);
    expect(engine.getSheetObject(object!.id)).toMatchObject({
      anchor: { cell: { row: 2, col: 2 } },
      chart: {
        categorySource: {
          range: { start: { row: 2, col: 3 }, end: { row: 3, col: 3 } },
        },
        source: {
          range: { start: { row: 1, col: 0 }, end: { row: 3, col: 2 } },
        },
        series: [{
          nameSource: { cell: { row: 1, col: 4 } },
          valuesSource: {
            range: { start: { row: 2, col: 4 }, end: { row: 3, col: 4 } },
          },
        }],
      },
    });
  });

  it("moves extended chart series, title, and axis references through structural edits", () => {
    const engine = createWorkbook();
    const sourceSheetId = firstSheetId(engine);
    const chartSheetId = engine.addSheet();
    const object = engine.createChartSheetObject(chartSheetId, {
      anchor: { cell: { row: 2, col: 2 } },
      chart: {
        type: "bubble",
        axes: {
          primaryValue: {
            title: {
              source: { cell: { row: 0, col: 6 }, sheetId: sourceSheetId },
            },
          },
        },
        series: [{
          bubbleSizeSource: {
            range: { start: { row: 1, col: 5 }, end: { row: 2, col: 5 } },
            sheetId: sourceSheetId,
          },
          nameSource: { cell: { row: 0, col: 4 }, sheetId: sourceSheetId },
          valuesSource: {
            range: { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
            sheetId: sourceSheetId,
          },
          xValuesSource: {
            range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
            sheetId: sourceSheetId,
          },
        }],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
          sheetId: sourceSheetId,
        },
        titleOptions: {
          source: { cell: { row: 0, col: 7 }, sheetId: sourceSheetId },
        },
      },
    });

    expect(engine.insertRows(sourceSheetId, 0)).toBe(true);
    expect(engine.getSheetObject(object!.id)?.chart).toMatchObject({
      type: "bubble",
      axes: {
        primaryValue: {
          title: { source: { cell: { row: 1, col: 6 } } },
        },
      },
      series: [{
        bubbleSizeSource: {
          range: { start: { row: 2, col: 5 }, end: { row: 3, col: 5 } },
        },
        nameSource: { cell: { row: 1, col: 4 } },
        valuesSource: {
          range: { start: { row: 2, col: 4 }, end: { row: 3, col: 4 } },
        },
        xValuesSource: {
          range: { start: { row: 2, col: 3 }, end: { row: 3, col: 3 } },
        },
      }],
      titleOptions: {
        source: { cell: { row: 1, col: 7 } },
      },
    });
  });

  it("clears range-backed chart sources when the source sheet is removed", () => {
    const engine = createWorkbook();
    const sourceSheetId = firstSheetId(engine);
    const chartSheetId = engine.addSheet();
    const object = engine.createChartSheetObject(chartSheetId, {
      anchor: { cell: { row: 0, col: 0 } },
      chart: {
        categorySource: {
          sheetId: sourceSheetId,
          range: {
            start: { row: 1, col: 0 },
            end: { row: 1, col: 0 },
          },
        },
        source: {
          kind: "range",
          sheetId: sourceSheetId,
          range: {
            start: { row: 0, col: 0 },
            end: { row: 1, col: 1 },
          },
          orientation: "columns",
        },
      },
    });

    expect(engine.removeSheet(sourceSheetId)).toBe(true);
    expect(engine.getSheetObject(object!.id)).toMatchObject({
      id: object!.id,
      sheetId: chartSheetId,
    });
    expect(engine.getSheetObject(object!.id)?.chart?.source).toBeUndefined();
    expect(engine.getSheetObject(object!.id)?.chart?.categorySource).toBeUndefined();
    expect(engine.getResolvedChartData(object!.id)).toBeNull();
  });

  it("clears table and named-range chart sources when their source sheet is removed", () => {
    const engine = createWorkbook();
    const sourceSheetId = firstSheetId(engine);
    const chartSheetId = engine.addSheet();
    engine.setCellInput(sourceSheetId, 0, 0, "Month");
    engine.setCellInput(sourceSheetId, 0, 1, "Revenue");
    engine.setCellInput(sourceSheetId, 1, 0, "Jan");
    engine.setCellInput(sourceSheetId, 1, 1, "10");
    const table = engine.createTableFromRange(sourceSheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    });
    expect(engine.defineNamedRange("ChartData", {
      sheetId: sourceSheetId,
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    })).toBe(true);
    const tableChart = engine.createChartSheetObject(chartSheetId, {
      anchor: { cell: { row: 0, col: 0 } },
      chart: {
        source: {
          kind: "table",
          tableId: table!.id,
          orientation: "columns",
        },
      },
    });
    const namedChart = engine.createChartSheetObject(chartSheetId, {
      anchor: { cell: { row: 5, col: 0 } },
      chart: {
        source: {
          kind: "namedRange",
          name: "ChartData",
          orientation: "columns",
        },
      },
    });

    expect(engine.removeSheet(sourceSheetId)).toBe(true);
    expect(engine.getSheetObject(tableChart!.id)?.chart?.source).toBeUndefined();
    expect(engine.getSheetObject(namedChart!.id)?.chart?.source).toBeUndefined();
    // The chart detaches, while Name Manager can still expose and repair the broken name.
    expect(engine.getNamedRange("ChartData")).toMatchObject({
      referenceError: ErrorType.REF,
    });
  });

  it("finds cells by formula text or displayed value with Excel options", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Sales");
    engine.setCellInput(sheetId, 0, 1, "salesforce");
    engine.setCellInput(sheetId, 0, 2, "SALES");
    engine.setCellInput(sheetId, 1, 0, "=SUM(2,3)");
    engine.setCellInput(sheetId, 1, 1, "5");

    expect(engine.findCells({
      sheetId,
      query: "sum",
      lookIn: "formulas",
    }).map((match) => match.address)).toEqual(["A2"]);

    expect(engine.findCells({
      sheetId,
      query: "5",
      lookIn: "values",
      matchEntireCell: true,
    }).map((match) => match.address)).toEqual(["A2", "B2"]);

    expect(engine.findCells({
      sheetId,
      query: "sales",
      matchCase: true,
    }).map((match) => match.address)).toEqual(["B1"]);

    expect(engine.findCells({
      sheetId,
      query: "sales",
      matchEntireCell: true,
    }).map((match) => match.address)).toEqual(["A1", "C1"]);

    expect(engine.findCells({
      sheetId,
      query: "sales",
      range: { start: { row: 0, col: 1 }, end: { row: 0, col: 2 } },
    }).map((match) => match.address)).toEqual(["B1", "C1"]);
  });

  it("uses Excel wildcard rules for Find queries", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "sat");
    engine.setCellInput(sheetId, 0, 1, "set");
    engine.setCellInput(sheetId, 0, 2, "started");
    engine.setCellInput(sheetId, 0, 3, "s*d");

    expect(engine.findCells({
      sheetId,
      query: "s?t",
      matchEntireCell: true,
    }).map((match) => match.address)).toEqual(["A1", "B1"]);

    expect(engine.findCells({
      sheetId,
      query: "s*d",
      matchEntireCell: true,
    }).map((match) => match.address)).toEqual(["C1", "D1"]);

    expect(engine.findCells({
      sheetId,
      query: "s~*d",
      matchEntireCell: true,
    }).map((match) => match.address)).toEqual(["D1"]);
  });

  it("orders Find results by rows or columns and wraps Find Next", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    const otherSheetId = engine.addSheet();
    expect(engine.renameSheet(otherSheetId, "Archive")).toBe(true);

    engine.setCellInput(sheetId, 0, 0, "needle");
    engine.setCellInput(sheetId, 0, 2, "needle");
    engine.setCellInput(sheetId, 2, 0, "needle");
    engine.setCellInput(otherSheetId, 0, 1, "needle");

    expect(engine.findCells({
      sheetId,
      query: "needle",
      searchBy: "rows",
    }).map((match) => match.address)).toEqual(["A1", "C1", "A3"]);

    expect(engine.findCells({
      sheetId,
      query: "needle",
      searchBy: "columns",
    }).map((match) => match.address)).toEqual(["A1", "A3", "C1"]);

    expect(engine.findNextCell({
      sheetId,
      query: "needle",
      startAfter: { sheetId, row: 0, col: 0 },
    })).toMatchObject({
      ok: true,
      match: { sheetId, address: "C1" },
    });

    expect(engine.findNextCell({
      sheetId,
      query: "needle",
      searchBy: "columns",
      startAfter: { sheetId, row: 0, col: 0 },
    })).toMatchObject({
      ok: true,
      match: { sheetId, address: "A3" },
    });

    expect(engine.findNextCell({
      sheetId,
      query: "needle",
      startAfter: { sheetId, row: 2, col: 0 },
    })).toMatchObject({
      ok: true,
      match: { sheetId, address: "A1" },
    });

    expect(engine.findNextCell({
      sheetId,
      query: "needle",
      within: "workbook",
      startAfter: { sheetId, row: 2, col: 0 },
    })).toMatchObject({
      ok: true,
      match: { sheetId: otherSheetId, address: "B1", label: "Archive!B1" },
    });
  });

  it("localizes formula text before searching formulas", () => {
    const engine = createWorkbook({ locale: "fr-FR", decimalSeparator: "," });
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "=SOMME(1;2)");

    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("=SUM(1,2)");
    expect(engine.findCells({
      sheetId,
      query: "SOMME",
      lookIn: "formulas",
    })).toMatchObject([
      {
        sheetId,
        address: "A1",
        text: "=SOMME(1;2)",
      },
    ]);
  });

  it("returns current regions, used ranges, and last used cells", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Region");
    engine.setCellInput(sheetId, 0, 1, "Value");
    engine.setCellInput(sheetId, 1, 0, "North");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 0, 3, "Separated");
    engine.formatCells(sheetId, [{ row: 7, col: 4 }], { bold: true });
    engine.patchBorderEdges(sheetId, [{
      key: createBorderEdgeKey("horizontal", 10, 8),
      owner: "start",
      style: { color: "#111827", lineStyle: "solid", width: 1 },
    }]);

    expect(engine.getCurrentRegion(sheetId, { row: 1, col: 1 })).toEqual({
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    });
    expect(engine.getUsedRange(sheetId)).toEqual({
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 9, col: 8 },
    });
    expect(engine.getLastUsedCell(sheetId)).toEqual({ row: 9, col: 8 });
  });

  it("returns single-cell current regions and no last used cell for an empty sheet", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    expect(engine.getCurrentRegion(sheetId, { row: 0, col: 0 })).toEqual({
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 0, col: 0 },
    });
    expect(engine.getUsedRange(sheetId)).toBeNull();
    expect(engine.getLastUsedCell(sheetId)).toBeNull();
  });

  it("stops current-region discovery once its growing bounds exceed a cell limit", () => {
    const engine = createWorkbook({ rows: 15, cols: 15 });
    const sheetId = firstSheetId(engine);
    for (let row = 0; row < 15; row += 1) {
      engine.setCellInput(sheetId, row, 7, "x");
    }
    for (let col = 0; col < 15; col += 1) {
      engine.setCellInput(sheetId, 7, col, "x");
    }

    expect(engine.getCurrentRegion(sheetId, { row: 7, col: 7 })).toEqual({
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 14, col: 14 },
    });
    const bounded = engine.getCurrentRegionWithinCellLimit(
      sheetId,
      { row: 7, col: 7 },
      20,
    );
    expect(bounded.exceededCellLimit).toBe(true);
    expect(bounded.bounds).not.toEqual(engine.getCurrentRegion(sheetId, { row: 7, col: 7 }));
    expect(
      (bounded.bounds!.bottomRight.row - bounded.bounds!.topLeft.row + 1)
      * (bounded.bounds!.bottomRight.col - bounded.bounds!.topLeft.col + 1),
    ).toBeGreaterThan(20);
  });

  it("finds Go To Special cell predicates in a bounded range", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    const bounds = {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 4 },
    };

    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "=A1+5");
    engine.setCellInput(sheetId, 0, 2, "=UNKNOWN()");
    engine.setCellInput(sheetId, 0, 3, '="hello"');
    engine.setCellInput(sheetId, 0, 4, "=A1>5");
    engine.setCellInput(sheetId, 1, 1, "text");
    engine.setCellInput(sheetId, 1, 2, "TRUE");

    expect(engine.findCellsByKind(sheetId, bounds, "blanks")).toEqual([
      { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } },
      { start: { row: 1, col: 3 }, end: { row: 1, col: 4 } },
    ]);
    expect(engine.findCellsByKind(sheetId, bounds, "constants")).toEqual([
      { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
      { start: { row: 1, col: 1 }, end: { row: 1, col: 2 } },
    ]);
    expect(engine.findCellsByKind(sheetId, bounds, "formulas")).toEqual([
      { start: { row: 0, col: 1 }, end: { row: 0, col: 4 } },
    ]);
    expect(engine.findCellsByKind(sheetId, bounds, "errors")).toEqual([
      { start: { row: 0, col: 2 }, end: { row: 0, col: 2 } },
    ]);
    expect(engine.findCellsByKind(sheetId, bounds, "constants", { valueTypes: ["numbers"] })).toEqual([
      { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
    ]);
    expect(engine.findCellsByKind(sheetId, bounds, "constants", { valueTypes: ["text"] })).toEqual([
      { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
    ]);
    expect(engine.findCellsByKind(sheetId, bounds, "constants", { valueTypes: ["logicals"] })).toEqual([
      { start: { row: 1, col: 2 }, end: { row: 1, col: 2 } },
    ]);
    expect(engine.findCellsByKind(sheetId, bounds, "formulas", { valueTypes: ["errors"] })).toEqual([
      { start: { row: 0, col: 2 }, end: { row: 0, col: 2 } },
    ]);
    expect(engine.findCellsByKind(sheetId, bounds, "formulas", { valueTypes: ["text", "logicals"] })).toEqual([
      { start: { row: 0, col: 3 }, end: { row: 0, col: 4 } },
    ]);
  });

  it("finds and coalesces data-validation coverage in a bounded range", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [
        { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
        { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
      ],
      values: ["North", "South"],
    })).not.toBeNull();
    expect(engine.addBooleanDataValidationRule(sheetId, {
      ranges: [{ start: { row: 1, col: 4 }, end: { row: 2, col: 4 } }],
    })).not.toBeNull();

    expect(engine.findCellsByKind(sheetId, {
      topLeft: { row: 0, col: 2 },
      bottomRight: { row: 3, col: 4 },
    }, "dataValidation")).toEqual([
      { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
      { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
    ]);
    expect(engine.getUsedRange(sheetId)).toEqual({
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 2, col: 4 },
    });
  });

  it("finds visible cells within a bounded range", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    const bounds = {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 3 },
    };

    expect(engine.hideRows(sheetId, 1)).toBe(true);
    expect(engine.hideColumns(sheetId, 2)).toBe(true);
    expect(engine.setFilteredRows(sheetId, [3])).toBe(true);

    expect(engine.findVisibleCells(sheetId, bounds)).toEqual([
      { start: { row: 0, col: 0 }, end: { row: 0, col: 1 } },
      { start: { row: 0, col: 3 }, end: { row: 0, col: 3 } },
      { start: { row: 2, col: 0 }, end: { row: 2, col: 1 } },
      { start: { row: 2, col: 3 }, end: { row: 2, col: 3 } },
    ]);
  });

  it("persists and restores workbook state through the persistence adapter", () => {
    const harness = createPersistedWorkbookHarness();
    const engine = createWorkbook({ persistence: harness.persistence });
    const sheetId = firstSheetId(engine);

    expect(engine.ensureGridSize(25, 12)).toBe(true);
    engine.setCellInput(sheetId, 0, 0, "7");
    engine.setCellInput(sheetId, 0, 1, "=A1+1");
    engine.formatCells(sheetId, [{ row: 0, col: 0 }], { bold: true });
    engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 1 } }],
      condition: {
        type: "cellValue",
        operator: "greaterThan",
        value: 5,
      },
      format: { bgColor: "#fce8e6" },
    });

    expect(harness.persistedState).not.toBeNull();

    const restoredEngine = createWorkbook({ persistence: harness.persistence });
    const restoredSheetId = firstSheetId(restoredEngine);

    expect(harness.persistedState?.config).toEqual({ rows: 25, cols: 12 });
    expect(restoredEngine.getState().config).toEqual({ rows: 25, cols: 12 });
    expect(restoredEngine.getCellData(restoredSheetId, 0, 0)?.input).toBe("7");
    expect(restoredEngine.getCellData(restoredSheetId, 0, 0)?.format).toEqual({ bold: true });
    expect(cellValue(restoredEngine, restoredSheetId, 0, 1)).toBe(8);
    expect(restoredEngine.getState().sheets[restoredSheetId].conditionalFormats).toHaveLength(1);
  });

  it("lets debounced persistence adapters defer whole-workbook snapshots", () => {
    let scheduledSnapshot: (() => PersistedState) | null = null;
    let savedState: PersistedState | null = null;
    const persistence: PersistenceAdapter = {
      load: () => null,
      save: (state) => {
        savedState = state;
      },
      scheduleSave: (createState) => {
        scheduledSnapshot = createState;
      },
    };
    const engine = createWorkbook({ persistence });
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "latest");

    expect(savedState).toBeNull();
    expect(scheduledSnapshot).not.toBeNull();
    const snapshot = scheduledSnapshot!();
    expect(snapshot.sheets[sheetId]?.cells["0,0"]?.input).toBe("latest");
    persistence.save(snapshot);
    expect(savedState).toEqual(snapshot);
  });

  it("expands grid size without shrinking and includes config in snapshots", () => {
    const engine = createWorkbook();

    expect(engine.getState().config).toEqual({ rows: 20, cols: 10 });
    expect(engine.ensureGridSize(12, 8)).toBe(false);
    expect(engine.getState().config).toEqual({ rows: 20, cols: 10 });

    expect(engine.ensureGridSize(25, 12)).toBe(true);
    expect(engine.getState().config).toEqual({ rows: 25, cols: 12 });

    const snapshot = engine.createDocumentSnapshot();
    const checkpoint = engine.captureDocumentHistoryCheckpoint();
    expect(snapshot.config).toEqual({ rows: 25, cols: 12 });

    expect(engine.ensureGridSize(30, 15)).toBe(true);
    expect(engine.restoreHistoryCheckpoint(checkpoint)).toBe(true);
    expect(engine.getState().config).toEqual({ rows: 25, cols: 12 });
  });

  it("expands one worksheet grid without changing sibling worksheet ranges", () => {
    const engine = createWorkbook();
    const targetSheetId = firstSheetId(engine);
    const siblingSheetId = engine.addSheet();

    expect(engine.getSheetGridSize(targetSheetId)).toEqual({ rows: 20, cols: 10 });
    expect(engine.getSheetGridSize(siblingSheetId)).toEqual({ rows: 20, cols: 10 });

    expect(engine.ensureSheetGridSize(targetSheetId, 200, 15)).toBe(true);
    expect(engine.getState().config).toEqual({ rows: 200, cols: 15 });
    expect(engine.getSheetGridSize(targetSheetId)).toEqual({ rows: 200, cols: 15 });
    expect(engine.getSheetGridSize(siblingSheetId)).toEqual({ rows: 20, cols: 10 });

    const restored = new SpreadsheetEngine({
      persistence: {
        load: () => engine.createPersistedState(),
        save: () => undefined,
      },
    });
    expect(restored.getSheetGridSize(targetSheetId)).toEqual({ rows: 200, cols: 15 });
    expect(restored.getSheetGridSize(siblingSheetId)).toEqual({ rows: 20, cols: 10 });
  });

  it("persists and snapshots freeze panes on worksheets", () => {
    const harness = createPersistedWorkbookHarness();
    const engine = createWorkbook({ persistence: harness.persistence });
    const sheetId = firstSheetId(engine);

    expect(engine.setFreezePanes(sheetId, 2, 1)).toBe(true);
    expect(harness.persistedState?.sheets[sheetId]).toMatchObject({
      frozenRows: 2,
      frozenColumns: 1,
    });

    const snapshot = engine.createDocumentSnapshot();
    const checkpoint = engine.captureDocumentHistoryCheckpoint();
    expect(snapshot.sheets[sheetId]).toMatchObject({
      frozenRows: 2,
      frozenColumns: 1,
    });

    expect(engine.setFreezePanes(sheetId, 0, 0)).toBe(true);
    expect(engine.restoreHistoryCheckpoint(checkpoint)).toBe(true);
    expect(engine.getState().sheets[sheetId]).toMatchObject({
      frozenRows: 2,
      frozenColumns: 1,
    });

    const restoredEngine = createWorkbook({ persistence: harness.persistence });
    const restoredSheetId = firstSheetId(restoredEngine);
    expect(restoredEngine.getState().sheets[restoredSheetId]).toMatchObject({
      frozenRows: 2,
      frozenColumns: 1,
    });
  });

  it("stores per-sheet gridline visibility and preserves it in snapshots and copies", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    expect(engine.getSheetGridlinesVisibility(sheetId)).toBe(true);
    expect(engine.setSheetGridlinesVisibility(sheetId, false)).toBe(true);
    expect(engine.setSheetGridlinesVisibility(sheetId, false)).toBe(false);
    expect(engine.getSheetGridlinesVisibility(sheetId)).toBe(false);

    const snapshot = engine.createDocumentSnapshot();
    const checkpoint = engine.captureDocumentHistoryCheckpoint();
    expect(snapshot.sheets[sheetId]?.showGridlines).toBe(false);

    const copiedSheetId = engine.duplicateSheet(sheetId);
    expect(copiedSheetId).not.toBeNull();
    expect(engine.getSheetGridlinesVisibility(copiedSheetId!)).toBe(false);

    expect(engine.setSheetGridlinesVisibility(sheetId, true)).toBe(true);
    expect(engine.restoreHistoryCheckpoint(checkpoint)).toBe(true);
    expect(engine.getSheetGridlinesVisibility(sheetId)).toBe(false);
    expect(engine.getSheetGridlinesVisibility("missing-sheet")).toBeNull();
  });

  it("creates isolated document snapshots and restores engine-issued checkpoints", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "2");
    engine.setCellInput(sheetId, 0, 1, "=A1+1");
    engine.formatCells(sheetId, [{ row: 0, col: 0 }], { bold: true });

    const snapshot = engine.createDocumentSnapshot();
    const checkpoint = engine.captureDocumentHistoryCheckpoint();

    engine.setCellInput(sheetId, 0, 0, "5");
    expect(cellValue(engine, sheetId, 0, 1)).toBe(6);
    expect(snapshot.sheets[sheetId].cells[cellKey(0, 0)]?.input).toBe("2");

    expect(engine.restoreHistoryCheckpoint(checkpoint)).toBe(true);

    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("2");
    expect(engine.getCellData(sheetId, 0, 0)?.format).toEqual({ bold: true });
    expect(cellValue(engine, sheetId, 0, 1)).toBe(3);
  });

  it("creates Excel-style table metadata with generated names and columns", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "10");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    });

    expect(table).toMatchObject({
      id: "table_1",
      name: "Table1",
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
      },
      hasHeaders: true,
      columns: [
        { id: "column_1", name: "Product", index: 0 },
        { id: "column_2", name: "Amount", index: 1 },
      ],
    });
    expect(engine.getTable("Table1")).toEqual(table);
    expect(engine.getTables()[table!.id]).toEqual(table);
  });

  it("generates Excel-style table column names for missing and duplicate headers", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Region");
    engine.setCellInput(sheetId, 0, 1, "Region");

    const withHeaders = engine.createTableFromRange(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 2, col: 2 },
      },
      { name: "SalesData", hasHeaders: true },
    );

    expect(withHeaders?.columns.map((column) => column.name)).toEqual([
      "Region",
      "Region2",
      "Column3",
    ]);

    const withoutHeaders = engine.createTableFromRange(
      sheetId,
      {
        topLeft: { row: 4, col: 0 },
        bottomRight: { row: 5, col: 1 },
      },
      { hasHeaders: false },
    );

    expect(withoutHeaders?.name).toBe("Table1");
    expect(withoutHeaders?.hasHeaders).toBe(false);
    expect(withoutHeaders?.columns.map((column) => column.name)).toEqual(["Column1", "Column2"]);
  });

  it("validates table names and rejects overlapping table ranges", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    expect(engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, { name: "Sales Table" })).toBeNull();
    expect(engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, { name: "A1" })).toBeNull();
    expect(engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, { name: "R1C1" })).toBeNull();
    expect(engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, { name: "C" })).toBeNull();

    expect(engine.defineNamedRange("Sales", {
      sheetId,
      start: { row: 9, col: 0 },
    })).toBe(true);
    expect(engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, { name: "Sales" })).toBeNull();

    const first = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, { name: "Orders" });
    expect(first?.name).toBe("Orders");

    expect(engine.createTableFromRange(sheetId, {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 3, col: 2 },
    }, { name: "Orders2" })).toBeNull();
    expect(engine.createTableFromRange(sheetId, {
      topLeft: { row: -1, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, { name: "OutOfGrid" })).toBeNull();
  });

  it("renames and removes table metadata through workbook methods", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Open");
    engine.setCellInput(sheetId, 1, 1, "10");
    const first = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, { name: "Orders" });
    const second = engine.createTableFromRange(sheetId, {
      topLeft: { row: 3, col: 0 },
      bottomRight: { row: 4, col: 1 },
    }, { name: "Archive" });
    engine.setCellInput(sheetId, 0, 3, "=SUM(Orders[Amount])");

    expect(first).not.toBeNull();
    expect(second).not.toBeNull();
    expect(cellValue(engine, sheetId, 0, 3)).toBe(10);
    expect(engine.renameTable(first!.id, "Archive")).toBe(false);
    expect(engine.renameTable(first!.id, "Q1_Orders")).toBe(true);
    expect(engine.getTable("Q1_Orders")?.id).toBe(first!.id);
    expect(engine.getTable("Orders")).toBeUndefined();
    expect(engine.getCellData(sheetId, 0, 3)?.input).toBe("=SUM(Q1_Orders[Amount])");
    expect(cellValue(engine, sheetId, 0, 3)).toBe(10);

    expect(engine.setFilterTargetColumnCriterion(
      { kind: "table", sheetId, tableId: first!.id },
      0,
      { type: "equals", value: "Closed" },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({ 1: true });

    expect(engine.removeTable("Q1_Orders")).toBe(true);
    expect(engine.getTable(first!.id)).toBeUndefined();
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({});
    expect(engine.removeTable(first!.id)).toBe(false);
    expect(engine.getTable(second!.id)?.name).toBe("Archive");
  });

  it("updates table style options without changing table structure", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "20");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 1 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();
    expect(table!.style).toEqual({
      showHeaderRow: true,
      showFilterButtons: true,
      bandedRows: true,
      bandedColumns: false,
      firstColumn: false,
      lastColumn: false,
    });

    expect(engine.setFilterTargetColumnCriterion(
      { kind: "table", sheetId, tableId: table!.id },
      0,
      { type: "equals", value: "Tea" },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({ 2: true });

    expect(engine.setTableStyleOptions(table!.id, {
      showHeaderRow: false,
      showFilterButtons: true,
      bandedRows: false,
      bandedColumns: true,
      firstColumn: true,
      lastColumn: true,
    })).toMatchObject({
      id: table!.id,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
      style: {
        showHeaderRow: false,
        showFilterButtons: false,
        bandedRows: false,
        bandedColumns: true,
        firstColumn: true,
        lastColumn: true,
      },
    });
    expect(engine.getTable(table!.id)?.hasHeaders).toBe(true);
    expect(engine.getTable(table!.id)?.filter).toBeUndefined();
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({});
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("Product");
    expect(engine.setTableStyleOptions(table!.id, { showHeaderRow: false })).toBeNull();
  });

  it("does not apply table filters or sorts while the header row is hidden", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Pending");
    engine.setCellInput(sheetId, 1, 1, "30");
    engine.setCellInput(sheetId, 2, 0, "Open");
    engine.setCellInput(sheetId, 2, 1, "10");
    engine.setCellInput(sheetId, 3, 0, "Closed");
    engine.setCellInput(sheetId, 3, 1, "20");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 1 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();

    const target = { kind: "table" as const, sheetId, tableId: table!.id };
    expect(engine.setTableStyleOptions(table!.id, { showHeaderRow: false })).toMatchObject({
      style: {
        showHeaderRow: false,
        showFilterButtons: false,
      },
    });

    expect(engine.setFilterTargetColumnCriterion(target, 0, { type: "equals", value: "Open" })).toBe(false);
    expect(engine.applyFilterTarget(
      target,
      { topLeft: { row: 0, col: 0 }, bottomRight: { row: 3, col: 1 } },
      { 0: { type: "equals", value: "Open" } },
    )).toBe(false);
    expect(engine.sortFilterTargetByColumn(target, 0, "asc")).toBe(false);
    expect(engine.sortFilterTargetByColor(target, 0, "bgColor")).toBe(false);

    expect(engine.getTable(table!.id)?.filter).toBeUndefined();
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({});
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Pending");
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Open");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Closed");
  });

  it("resizes table metadata and preserves valid filter state", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 0, 2, "Region");
    engine.setCellInput(sheetId, 0, 3, "Channel");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 1, 2, "West");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "20");
    engine.setCellInput(sheetId, 2, 2, "East");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 2 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();
    const target = { kind: "table" as const, sheetId, tableId: table!.id };

    expect(engine.setFilterTargetColumnCriterion(target, 0, { type: "equals", value: "Tea" })).toBe(true);
    expect(engine.setFilterTargetColumnCriterion(target, 2, { type: "equals", value: "West" })).toBe(true);
    expect(engine.sortFilterTargetByColumn(target, 1, "asc")).toBe(true);

    const shrunk = engine.resizeTable(table!.id, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 1 },
    });
    expect(shrunk).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
      columns: [
        { name: "Product", index: 0 },
        { name: "Amount", index: 1 },
      ],
      filter: {
        criteria: {
          0: { type: "equals", value: "Tea" },
        },
        sort: {
          kind: "value",
          col: 1,
          order: "asc",
        },
      },
    });
    expect(engine.getTable(table!.id)?.filter?.criteria[2]).toBeUndefined();

    const expanded = engine.resizeTable(table!.id, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 3 },
    });
    expect(expanded?.columns.map((column) => column.name)).toEqual([
      "Product",
      "Amount",
      "Region",
      "Channel",
    ]);
  });

  it("adds table total rows with SUBTOTAL formulas outside filters and sorts", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Open");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "Closed");
    engine.setCellInput(sheetId, 2, 1, "20");
    engine.setCellInput(sheetId, 3, 0, "Open");
    engine.setCellInput(sheetId, 3, 1, "30");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 1 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();

    expect(engine.setTableTotalRow(table!.id, true)).toMatchObject({
      showTotals: true,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 4, col: 1 },
      },
    });
    expect(engine.getCellData(sheetId, 4, 0)?.input).toBe("Total");

    expect(engine.setTableColumnTotal(table!.id, 1, "sum")?.columns[1].total)
      .toEqual({ function: "sum" });
    expect(engine.getCellData(sheetId, 4, 1)?.input).toBe("=SUBTOTAL(109,[Amount])");
    expect(cellValue(engine, sheetId, 4, 1)).toBe(60);

    expect(engine.setTableColumnTotal(table!.id, 1, "var")?.columns[1].total)
      .toEqual({ function: "var" });
    expect(engine.getCellData(sheetId, 4, 1)?.input).toBe("=SUBTOTAL(110,[Amount])");
    expect(cellValue(engine, sheetId, 4, 1)).toBe(100);

    expect(engine.setTableColumnTotal(table!.id, 1, "sum")?.columns[1].total)
      .toEqual({ function: "sum" });

    expect(engine.setFilterTargetColumnCriterion(
      { kind: "table", sheetId, tableId: table!.id },
      0,
      { type: "equals", value: "Open" },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({ 2: true });
    expect(cellValue(engine, sheetId, 4, 1)).toBe(40);

    expect(engine.sortFilterTargetByColumn(
      { kind: "table", sheetId, tableId: table!.id },
      1,
      "desc",
    )).toBe(true);
    expect(engine.getCellData(sheetId, 4, 0)?.input).toBe("Total");
    expect(engine.getCellData(sheetId, 4, 1)?.input).toBe("=SUBTOTAL(109,[Amount])");

    expect(engine.setTableTotalRow(table!.id, false)).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      },
    });
    expect(engine.getCellData(sheetId, 4, 0)).toBeUndefined();
    expect(engine.getCellData(sheetId, 4, 1)).toBeUndefined();
  });

  it("resolves Excel-style structured references against workbook tables", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 0, 2, "Double");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "20");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 2 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();

    engine.setCellInput(sheetId, 0, 4, "=SUM(SalesData[Amount])");
    engine.setCellInput(sheetId, 1, 2, "=[@Amount]*2");
    engine.setCellInput(sheetId, 2, 2, "=[@[Amount]]*2");
    engine.setCellInput(sheetId, 1, 4, "=SalesData[[#Headers],[Amount]]");

    expect(cellValue(engine, sheetId, 0, 4)).toBe(30);
    expect(cellValue(engine, sheetId, 1, 2)).toBe(20);
    expect(cellValue(engine, sheetId, 2, 2)).toBe(40);
    expect(cellValue(engine, sheetId, 1, 4)).toBe("Amount");

    engine.setCellInput(sheetId, 2, 1, "25");
    expect(cellValue(engine, sheetId, 0, 4)).toBe(35);
    expect(cellValue(engine, sheetId, 2, 2)).toBe(50);

    engine.setCellInput(sheetId, 3, 0, "Cake");
    engine.setCellInput(sheetId, 3, 1, "5");
    expect(engine.getTable("SalesData")).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 2 },
      },
    });
    expect(cellValue(engine, sheetId, 0, 4)).toBe(40);

    engine.setCellInput(sheetId, 3, 1, "7");
    expect(cellValue(engine, sheetId, 0, 4)).toBe(42);

    expect(engine.setTableTotalRow("SalesData", true)).not.toBeNull();
    expect(engine.setTableColumnTotal("SalesData", 1, "sum")).not.toBeNull();
    engine.setCellInput(sheetId, 2, 4, "=SalesData[[#Totals],[Amount]]");
    expect(cellValue(engine, sheetId, 2, 4)).toBe(42);

    engine.setCellInput(sheetId, 0, 1, "Revenue");
    expect(engine.getTable("SalesData")?.columns.map((column) => column.name)).toEqual([
      "Product",
      "Revenue",
      "Double",
    ]);
    expect(engine.getCellData(sheetId, 0, 4)?.input).toBe("=SUM(SalesData[Revenue])");
    expect(engine.getCellData(sheetId, 1, 2)?.input).toBe("=[@[Revenue]]*2");
    expect(engine.getCellData(sheetId, 2, 2)?.input).toBe("=[@[Revenue]]*2");
    expect(engine.getCellData(sheetId, 1, 4)?.input).toBe("=SalesData[[#Headers],[Revenue]]");
    expect(engine.getCellData(sheetId, 2, 4)?.input).toBe("=SalesData[[#Totals],[Revenue]]");
    expect(engine.getCellData(sheetId, 4, 1)?.input).toBe("=SUBTOTAL(109,[Revenue])");
    expect(cellValue(engine, sheetId, 0, 4)).toBe(42);
    expect(cellValue(engine, sheetId, 2, 2)).toBe(50);
    expect(cellValue(engine, sheetId, 2, 4)).toBe(42);

    engine.setCellInput(sheetId, 0, 1, "Product");
    expect(engine.getTable("SalesData")?.columns.map((column) => column.name)).toEqual([
      "Product",
      "Product2",
      "Double",
    ]);
    expect(engine.getCellData(sheetId, 0, 4)?.input).toBe("=SUM(SalesData[Product2])");
    expect(engine.getCellData(sheetId, 1, 2)?.input).toBe("=[@[Product2]]*2");
    expect(engine.getCellData(sheetId, 2, 2)?.input).toBe("=[@[Product2]]*2");
    expect(engine.getCellData(sheetId, 4, 1)?.input).toBe("=SUBTOTAL(109,[Product2])");
    expect(cellValue(engine, sheetId, 0, 4)).toBe(42);
  });

  it("resolves structured reference spans, areas, and special column names", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Sales Amount");
    engine.setCellInput(sheetId, 0, 2, "Tax %");
    engine.setCellInput(sheetId, 0, 3, "Net Total");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 1, 2, "1");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "20");
    engine.setCellInput(sheetId, 2, 2, "2");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 3 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();

    engine.setCellInput(sheetId, 1, 3, "=[@[Sales Amount]]-[@[Tax %]]");
    engine.setCellInput(sheetId, 0, 5, "=SUM(SalesData[[Sales Amount]:[Tax %]])");
    engine.setCellInput(sheetId, 1, 5, "=SUM(SalesData[[#Data],[Sales Amount]:[Tax %]])");
    engine.setCellInput(sheetId, 2, 5, "=SUM(SalesData[#Data])");
    engine.setCellInput(sheetId, 3, 5, "=SalesData[[#Headers],[Tax %]]");
    engine.setCellInput(sheetId, 4, 5, "=SalesData[@[Sales Amount]]");
    engine.setCellInput(sheetId, 5, 5, "=SalesData[[#This Row],[Sales Amount]]");

    expect(cellValue(engine, sheetId, 1, 3)).toBe(9);
    expect(cellValue(engine, sheetId, 2, 3)).toBe(18);
    expect(cellValue(engine, sheetId, 0, 5)).toBe(33);
    expect(cellValue(engine, sheetId, 1, 5)).toBe(33);
    expect(cellValue(engine, sheetId, 2, 5)).toBe(60);
    expect(cellValue(engine, sheetId, 3, 5)).toBe("Tax %");
    expect(unwrapCellValue(engine.getCellData(sheetId, 4, 5)?.value ?? null)).toBeInstanceOf(SpreadsheetError);
    expect(unwrapCellValue(engine.getCellData(sheetId, 5, 5)?.value ?? null)).toBeInstanceOf(SpreadsheetError);

    expect(engine.setTableTotalRow("SalesData", true)).not.toBeNull();
    expect(engine.setTableColumnTotal("SalesData", 1, "sum")).not.toBeNull();
    engine.setCellInput(sheetId, 6, 5, "=SalesData[[#Totals],[Sales Amount]]");
    expect(cellValue(engine, sheetId, 6, 5)).toBe(30);

    engine.setCellInput(sheetId, 0, 2, "Tax Total %");
    expect(engine.getTable("SalesData")?.columns.map((column) => column.name)).toEqual([
      "Product",
      "Sales Amount",
      "Tax Total %",
      "Net Total",
    ]);
    expect(engine.getCellData(sheetId, 1, 3)?.input).toBe("=[@[Sales Amount]]-[@[Tax Total %]]");
    expect(engine.getCellData(sheetId, 0, 5)?.input).toBe("=SUM(SalesData[[Sales Amount]:[Tax Total %]])");
    expect(engine.getCellData(sheetId, 1, 5)?.input).toBe("=SUM(SalesData[[#Data],[Sales Amount]:[Tax Total %]])");
    expect(engine.getCellData(sheetId, 3, 5)?.input).toBe("=SalesData[[#Headers],[Tax Total %]]");
    expect(engine.getCellData(sheetId, 6, 5)?.input).toBe("=SalesData[[#Totals],[Sales Amount]]");
    expect(cellValue(engine, sheetId, 1, 3)).toBe(9);
    expect(cellValue(engine, sheetId, 0, 5)).toBe(33);
    expect(cellValue(engine, sheetId, 3, 5)).toBe("Tax Total %");
  });

  it("keeps current-row structured references aligned after table sorting", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 0, 2, "Price");
    engine.setCellInput(sheetId, 0, 3, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 1, 2, "5");
    engine.setCellInput(sheetId, 2, 0, "Banana");
    engine.setCellInput(sheetId, 2, 1, "4");
    engine.setCellInput(sheetId, 2, 2, "6");
    engine.setCellInput(sheetId, 3, 0, "Coffee");
    engine.setCellInput(sheetId, 3, 1, "3");
    engine.setCellInput(sheetId, 3, 2, "7");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 3 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();
    engine.setCellInput(sheetId, 1, 3, "=[@Qty]*[@Price]");

    expect(engine.sortFilterTargetByColumn(
      { kind: "table", sheetId, tableId: table!.id },
      0,
      "asc",
    )).toBe(true);

    expect([
      cellValue(engine, sheetId, 1, 0),
      cellValue(engine, sheetId, 2, 0),
      cellValue(engine, sheetId, 3, 0),
    ]).toEqual(["Banana", "Coffee", "Tea"]);
    expect(engine.getCellData(sheetId, 1, 3)?.input).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 2, 3)?.input).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 3, 3)?.input).toBe("=[@Qty]*[@Price]");
    expect(cellValue(engine, sheetId, 1, 3)).toBe(24);
    expect(cellValue(engine, sheetId, 2, 3)).toBe(21);
    expect(cellValue(engine, sheetId, 3, 3)).toBe(10);
  });

  it("fills and extends Excel-style table calculated columns", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 0, 2, "Price");
    engine.setCellInput(sheetId, 0, 3, "Amount");
    engine.setCellInput(sheetId, 0, 4, "Tax");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 1, 2, "5");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "3");
    engine.setCellInput(sheetId, 2, 2, "7");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 4 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();

    engine.setCellInput(sheetId, 1, 3, "=[@Qty]*[@Price]");
    expect(engine.getTable("SalesData")?.columns[3]?.calculatedFormula).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 1, 3)?.input).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 2, 3)?.input).toBe("=[@Qty]*[@Price]");
    expect(cellValue(engine, sheetId, 1, 3)).toBe(10);
    expect(cellValue(engine, sheetId, 2, 3)).toBe(21);

    engine.setCellInput(sheetId, 1, 4, "=B2*0.1");
    expect(engine.getTable("SalesData")?.columns[4]?.calculatedFormula).toBe("=B2*0.1");
    expect(engine.getCellData(sheetId, 1, 4)?.input).toBe("=B2*0.1");
    expect(engine.getCellData(sheetId, 2, 4)?.input).toBe("=B3*0.1");
    expect(cellValue(engine, sheetId, 1, 4)).toBeCloseTo(0.2);
    expect(cellValue(engine, sheetId, 2, 4)).toBeCloseTo(0.3);

    engine.setCellInput(sheetId, 3, 0, "Cake");
    engine.setCellInput(sheetId, 3, 1, "4");
    engine.setCellInput(sheetId, 3, 2, "6");
    expect(engine.getTable("SalesData")).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 4 },
      },
    });
    expect(engine.getCellData(sheetId, 3, 3)?.input).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 3, 4)?.input).toBe("=B4*0.1");
    expect(cellValue(engine, sheetId, 3, 3)).toBe(24);
    expect(cellValue(engine, sheetId, 3, 4)).toBeCloseTo(0.4);

    engine.setCellInput(sheetId, 2, 4, "");
    expect(engine.getTable("SalesData")?.columns[4]?.calculatedFormula).toBe("=B2*0.1");
    expect(engine.getTable("SalesData")?.columns[4]?.calculatedFormulaOverrides).toEqual({
      2: true,
    });
    expect(engine.getCellData(sheetId, 2, 4)).toBeUndefined();

    expect(engine.insertTableRows("SalesData", 1)).not.toBeNull();
    engine.setCellInput(sheetId, 2, 1, "5");
    engine.setCellInput(sheetId, 2, 2, "8");
    expect(engine.getCellData(sheetId, 2, 3)?.input).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 2, 4)?.input).toBe("=B3*0.1");
    expect(engine.getCellData(sheetId, 3, 4)).toBeUndefined();
    expect(engine.getCellData(sheetId, 4, 4)?.input).toBe("=B5*0.1");
    expect(engine.getTable("SalesData")?.columns[4]?.calculatedFormulaOverrides).toEqual({
      3: true,
    });
    expect(cellValue(engine, sheetId, 2, 3)).toBe(40);
    expect(cellValue(engine, sheetId, 2, 4)).toBeCloseTo(0.5);

    engine.setCellInput(sheetId, 3, 4, "=B4*0.1");
    expect(engine.getTable("SalesData")?.columns[4]?.calculatedFormulaOverrides).toBeUndefined();
    expect(engine.getCellData(sheetId, 3, 4)?.input).toBe("=B4*0.1");

    engine.clearCells(sheetId, [
      { row: 1, col: 4 },
      { row: 2, col: 4 },
      { row: 3, col: 4 },
      { row: 4, col: 4 },
    ]);
    expect(engine.getTable("SalesData")?.columns[4]?.calculatedFormula).toBeUndefined();
    expect(engine.getTable("SalesData")?.columns[4]?.calculatedFormulaOverrides).toBeUndefined();
  });

  it("auto-expands Excel-style tables from adjacent input and paste", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 0, 2, "Price");
    engine.setCellInput(sheetId, 0, 3, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 1, 2, "5");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "3");
    engine.setCellInput(sheetId, 2, 2, "7");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 3 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();

    engine.setCellInput(sheetId, 1, 3, "=[@Qty]*[@Price]");
    engine.setCellInput(sheetId, 3, 1, "4");
    expect(engine.getTable("SalesData")).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 3 },
      },
    });
    expect(engine.getCellData(sheetId, 3, 3)?.input).toBe("=[@Qty]*[@Price]");

    engine.setCellInput(sheetId, 3, 2, "6");
    expect(cellValue(engine, sheetId, 3, 3)).toBe(24);

    engine.setCellInput(sheetId, 1, 4, "=[@Amount]*0.1");
    expect(engine.getTable("SalesData")?.columns.map((column) => column.name)).toEqual([
      "Product",
      "Qty",
      "Price",
      "Amount",
      "Column5",
    ]);
    expect(engine.getCellData(sheetId, 0, 4)?.input).toBe("Column5");
    expect(engine.getCellData(sheetId, 1, 4)?.input).toBe("=[@Amount]*0.1");
    expect(engine.getCellData(sheetId, 2, 4)?.input).toBe("=[@Amount]*0.1");
    expect(engine.getCellData(sheetId, 3, 4)?.input).toBe("=[@Amount]*0.1");
    expect(cellValue(engine, sheetId, 3, 4)).toBeCloseTo(2.4);

    engine.writeCells([
      { kind: "input", sheetId, row: 4, col: 0, input: "Cake" },
      { kind: "input", sheetId, row: 4, col: 1, input: "5" },
      { kind: "input", sheetId, row: 4, col: 2, input: "8" },
      { kind: "input", sheetId, row: 5, col: 0, input: "Pie" },
      { kind: "input", sheetId, row: 5, col: 1, input: "6" },
      { kind: "input", sheetId, row: 5, col: 2, input: "9" },
    ]);
    expect(engine.getTable("SalesData")).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 5, col: 4 },
      },
    });
    expect(engine.getCellData(sheetId, 4, 3)?.input).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 5, 3)?.input).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 4, 4)?.input).toBe("=[@Amount]*0.1");
    expect(engine.getCellData(sheetId, 5, 4)?.input).toBe("=[@Amount]*0.1");
    expect(cellValue(engine, sheetId, 4, 3)).toBe(40);
    expect(cellValue(engine, sheetId, 5, 3)).toBe(54);

    engine.setCellInput(sheetId, 6, 3, "manual");
    expect(engine.getTable("SalesData")).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 6, col: 4 },
      },
    });
    expect(engine.getCellData(sheetId, 6, 3)?.input).toBe("manual");
    expect(engine.getTable("SalesData")?.columns[3]?.calculatedFormulaOverrides).toEqual({
      6: true,
    });

    engine.writeCells([
      { kind: "input", sheetId, row: 7, col: 0, input: "Jam" },
      { kind: "input", sheetId, row: 7, col: 1, input: "7" },
      { kind: "input", sheetId, row: 7, col: 5, input: "Outside" },
    ]);
    expect(engine.getTable("SalesData")).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 7, col: 4 },
      },
    });
    expect(engine.getCellData(sheetId, 7, 5)?.input).toBe("Outside");
  });

  it("auto-expands Excel-style tables for adjacent whitespace-only text", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "2");
    expect(engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, { name: "SalesData" })).not.toBeNull();

    expect(engine.setCellInput(sheetId, 2, 0, "   ")).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 2, 0)).toMatchObject({
      input: "   ",
      value: "   ",
      source: { kind: "text" },
    });
    expect(engine.getTable("SalesData")).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
    });

    expect(engine.setCellInput(sheetId, 3, 0, "")).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 3, 0)).toBeUndefined();
    expect(engine.getTable("SalesData")).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
    });
  });

  it("auto-expands tables from one contiguous paste rectangle and reapplies followers", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 0, 2, "Price");
    engine.setCellInput(sheetId, 0, 3, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 1, 2, "5");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "3");
    engine.setCellInput(sheetId, 2, 2, "7");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 3 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();
    engine.setCellInput(sheetId, 1, 3, "=[@Qty]*[@Price]");
    expect(engine.setFilterTargetColumnCriterion(
      { kind: "table", sheetId, tableId: table!.id },
      0,
      { type: "equals", value: "Tea" },
    )).toBe(true);

    engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 4, input: "Tax" },
      { kind: "input", sheetId, row: 1, col: 4, input: "=[@Amount]*0.1" },
      { kind: "input", sheetId, row: 3, col: 0, input: "Tea" },
      { kind: "input", sheetId, row: 3, col: 1, input: "5" },
      { kind: "input", sheetId, row: 3, col: 2, input: "8" },
      { kind: "input", sheetId, row: 4, col: 0, input: "Cake" },
      { kind: "input", sheetId, row: 4, col: 1, input: "6" },
      { kind: "input", sheetId, row: 4, col: 2, input: "9" },
    ]);

    expect(engine.getTable("SalesData")).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 4, col: 4 },
      },
      columns: [
        { name: "Product" },
        { name: "Qty" },
        { name: "Price" },
        { name: "Amount", calculatedFormula: "=[@Qty]*[@Price]" },
        { name: "Tax", calculatedFormula: "=[@Amount]*0.1" },
      ],
    });
    expect(engine.getCellData(sheetId, 3, 3)?.input).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 4, 3)?.input).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 2, 4)?.input).toBe("=[@Amount]*0.1");
    expect(engine.getCellData(sheetId, 3, 4)?.input).toBe("=[@Amount]*0.1");
    expect(engine.getCellData(sheetId, 4, 4)?.input).toBe("=[@Amount]*0.1");
    expect(cellValue(engine, sheetId, 3, 3)).toBe(40);
    expect(cellValue(engine, sheetId, 4, 4)).toBeCloseTo(5.4);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true, 4: true });
  });

  it("requires contiguous adjacent input before auto-expanding table rows and columns", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "3");

    expect(engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 1 },
    }, { name: "SalesData" })).not.toBeNull();

    engine.writeCells([
      { kind: "input", sheetId, row: 3, col: 0, input: "Cake" },
      { kind: "input", sheetId, row: 5, col: 0, input: "Pie" },
      { kind: "input", sheetId, row: 0, col: 3, input: "SkippedColumn" },
    ]);

    expect(engine.getTable("SalesData")).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      },
    });
    expect(engine.getCellData(sheetId, 5, 0)?.input).toBe("Pie");
    expect(engine.getCellData(sheetId, 0, 3)?.input).toBe("SkippedColumn");
  });

  it("reapplies table filters after auto-expanding a row", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Open");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "Closed");
    engine.setCellInput(sheetId, 2, 1, "20");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 1 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();
    expect(engine.setFilterTargetColumnCriterion(
      { kind: "table", sheetId, tableId: table!.id },
      0,
      { type: "equals", value: "Open" },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true });

    engine.setCellInput(sheetId, 3, 0, "Closed");
    expect(engine.getTable("SalesData")).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      },
    });
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true, 3: true });
  });

  it("does not auto-expand total-row tables from input below the totals row", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "20");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 1 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();
    expect(engine.setTableTotalRow(table!.id, true)).not.toBeNull();
    expect(engine.setTableColumnTotal(table!.id, 1, "sum")).not.toBeNull();

    engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 2, input: "Tax" },
      { kind: "input", sheetId, row: 4, col: 0, input: "Outside" },
    ]);

    expect(engine.getTable("SalesData")).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 2 },
      },
      showTotals: true,
    });
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Total");
    expect(engine.getCellData(sheetId, 3, 1)?.input).toBe("=SUBTOTAL(109,[Amount])");
    expect(engine.getCellData(sheetId, 4, 0)?.input).toBe("Outside");
  });

  it("keeps table totals aligned when auto-expanding a column", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "20");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 1 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();
    expect(engine.setTableTotalRow(table!.id, true)).not.toBeNull();
    expect(engine.setTableColumnTotal(table!.id, 1, "sum")).not.toBeNull();

    engine.setCellInput(sheetId, 0, 2, "Tax");
    expect(engine.getTable("SalesData")).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 2 },
      },
      showTotals: true,
    });
    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("Tax");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Total");
    expect(engine.getCellData(sheetId, 3, 1)?.input).toBe("=SUBTOTAL(109,[Amount])");
    expect(engine.getCellData(sheetId, 3, 2)).toBeUndefined();
    expect(cellValue(engine, sheetId, 3, 1)).toBe(30);
  });

  it("inserts and deletes table body rows while keeping totals and filters aligned", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Open");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "Closed");
    engine.setCellInput(sheetId, 2, 1, "20");
    engine.setCellInput(sheetId, 3, 0, "Open");
    engine.setCellInput(sheetId, 3, 1, "30");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 1 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();
    expect(engine.setTableTotalRow(table!.id, true)).not.toBeNull();
    expect(engine.setTableColumnTotal(table!.id, 1, "sum")).not.toBeNull();
    expect(engine.setFilterTargetColumnCriterion(
      { kind: "table", sheetId, tableId: table!.id },
      0,
      { type: "equals", value: "Open" },
    )).toBe(true);

    const inserted = engine.insertTableRows(table!.id, 1);
    expect(inserted).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 5, col: 1 },
      },
      showTotals: true,
    });
    expect(engine.getCellData(sheetId, 2, 0)).toBeUndefined();
    expect(engine.getCellData(sheetId, 5, 0)?.input).toBe("Total");
    expect(engine.getCellData(sheetId, 5, 1)?.input).toBe("=SUBTOTAL(109,[Amount])");
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true, 3: true });
    expect(cellValue(engine, sheetId, 5, 1)).toBe(40);

    engine.setCellInput(sheetId, 2, 0, "Open");
    engine.setCellInput(sheetId, 2, 1, "40");
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 3: true });
    expect(cellValue(engine, sheetId, 5, 1)).toBe(80);

    const deleted = engine.deleteTableRows(table!.id, 1);
    expect(deleted).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 4, col: 1 },
      },
      showTotals: true,
    });
    expect(engine.getCellData(sheetId, 4, 0)?.input).toBe("Total");
    expect(engine.getCellData(sheetId, 4, 1)?.input).toBe("=SUBTOTAL(109,[Amount])");
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true });
    expect(cellValue(engine, sheetId, 4, 1)).toBe(40);
  });

  it("removes duplicate table rows using selected columns without moving outside cells", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 0, 2, "Price");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 1, 2, "5");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "3");
    engine.setCellInput(sheetId, 2, 2, "7");
    engine.setCellInput(sheetId, 3, 0, "tea");
    engine.setCellInput(sheetId, 3, 1, "2");
    engine.setCellInput(sheetId, 3, 2, "9");
    engine.setCellInput(sheetId, 3, 4, "outside");
    engine.setCellInput(sheetId, 4, 0, "Mint");
    engine.setCellInput(sheetId, 4, 1, "4");
    engine.setCellInput(sheetId, 4, 2, "11");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 4, col: 2 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();
    expect(engine.setTableTotalRow(table!.id, true)).not.toBeNull();
    expect(engine.setTableColumnTotal(table!.id, 2, "sum")).not.toBeNull();
    expect(engine.setFilterTargetColumnCriterion(
      { kind: "table", sheetId, tableId: table!.id },
      1,
      { type: "greaterThanOrEqual", value: 3 },
    )).toBe(true);

    const result = engine.removeTableDuplicates(table!.id, [0, 1]);
    expect(result).toMatchObject({
      removedRowCount: 1,
      uniqueRowCount: 3,
      table: {
        range: {
          start: { row: 0, col: 0 },
          end: { row: 4, col: 2 },
        },
        showTotals: true,
      },
    });

    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Tea");
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Coffee");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Mint");
    expect(engine.getCellData(sheetId, 3, 2)?.input).toBe("11");
    expect(engine.getCellData(sheetId, 3, 4)?.input).toBe("outside");
    expect(engine.getCellData(sheetId, 4, 0)?.input).toBe("Total");
    expect(engine.getCellData(sheetId, 4, 2)?.input).toBe("=SUBTOTAL(109,[Price])");
    expect(engine.getCellData(sheetId, 5, 0)).toBeUndefined();
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 1: true });
    expect(cellValue(engine, sheetId, 4, 2)).toBe(18);

    expect(engine.removeTableDuplicates(table!.id, [0, 1])).toMatchObject({
      removedRowCount: 0,
      uniqueRowCount: 3,
    });
  });

  it("removes duplicate rows from an ordinary range while preserving headers and outside cells", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 0, 2, "Total");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 1, 2, "=B2*10");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "3");
    engine.setCellInput(sheetId, 2, 2, "=B3*10");
    engine.setCellInput(sheetId, 3, 0, "tea");
    engine.setCellInput(sheetId, 3, 1, "2");
    engine.setCellInput(sheetId, 3, 2, "=B4*100");
    engine.setCellInput(sheetId, 4, 0, "Mint");
    engine.setCellInput(sheetId, 4, 1, "4");
    engine.setCellInput(sheetId, 4, 2, "=B5*2");
    engine.formatCells(sheetId, [{ row: 4, col: 0 }], { bold: true });
    engine.setCellInput(sheetId, 4, 4, "outside");

    const range = {
      start: { row: 0, col: 0 },
      end: { row: 4, col: 2 },
    };
    expect(engine.canRemoveDuplicatesFromRange(sheetId, range, [0, 1], {
      hasHeaders: true,
    })).toBe(true);

    expect(engine.removeDuplicatesFromRange(sheetId, range, [0, 1], {
      hasHeaders: true,
    })).toEqual({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 2 },
      },
      removedRowCount: 1,
      uniqueRowCount: 3,
    });

    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("Product");
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Tea");
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Coffee");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Mint");
    expect(engine.getCellData(sheetId, 3, 0)?.format?.bold).toBe(true);
    expect(engine.getCellData(sheetId, 3, 2)?.input).toBe("=B4*2");
    expect(cellValue(engine, sheetId, 3, 2)).toBe(8);
    expect(engine.getCellData(sheetId, 4, 0)).toBeUndefined();
    expect(engine.getCellData(sheetId, 4, 4)?.input).toBe("outside");
  });

  it("rejects ordinary range duplicate removal across structured cells", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    engine.setCellInput(sheetId, 0, 0, "A");
    engine.setCellInput(sheetId, 1, 0, "x");
    engine.setCellInput(sheetId, 2, 0, "x");
    expect(engine.mergeRange(sheetId, {
      topLeft: { row: 1, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }).ok).toBe(true);

    const range = {
      start: { row: 0, col: 0 },
      end: { row: 2, col: 1 },
    };
    expect(engine.canRemoveDuplicatesFromRange(sheetId, range, [0], {
      hasHeaders: true,
    })).toBe(false);
    expect(engine.removeDuplicatesFromRange(sheetId, range, [0], {
      hasHeaders: true,
    })).toBeNull();
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("x");
  });

  it("keeps typed comparison values distinct while matching case-insensitive text", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    expect(engine.writeCells([
      {
        kind: "literal-value",
        sheetId,
        row: 0,
        col: 0,
        input: "TRUE",
        value: true,
        source: { kind: "boolean" },
      },
      {
        kind: "literal-value",
        sheetId,
        row: 1,
        col: 0,
        input: "true",
        value: "true",
        source: { kind: "text" },
      },
      {
        kind: "literal-value",
        sheetId,
        row: 2,
        col: 0,
        input: "TRUE",
        value: true,
        source: { kind: "boolean" },
      },
      {
        kind: "literal-value",
        sheetId,
        row: 3,
        col: 0,
        input: "TRUE",
        value: "TRUE",
        source: { kind: "text" },
      },
    ]).ok).toBe(true);

    expect(engine.removeDuplicatesFromRange(sheetId, {
      start: { row: 0, col: 0 },
      end: { row: 3, col: 0 },
    }, [0])).toMatchObject({
      removedRowCount: 2,
      uniqueRowCount: 2,
    });
    expect(engine.getCellData(sheetId, 0, 0)?.value).toBe(true);
    expect(engine.getCellData(sheetId, 1, 0)?.value).toBe("true");
    expect(engine.getCellData(sheetId, 2, 0)).toBeUndefined();
  });

  it("sorts table rows by multiple columns without moving outside cells or totals", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Region");
    engine.setCellInput(sheetId, 0, 1, "Product");
    engine.setCellInput(sheetId, 0, 2, "Qty");
    engine.setCellInput(sheetId, 0, 3, "Price");
    engine.setCellInput(sheetId, 1, 0, "West");
    engine.setCellInput(sheetId, 1, 1, "Tea");
    engine.setCellInput(sheetId, 1, 2, "1");
    engine.setCellInput(sheetId, 1, 3, "5");
    engine.setCellInput(sheetId, 2, 0, "East");
    engine.setCellInput(sheetId, 2, 1, "Pear");
    engine.setCellInput(sheetId, 2, 2, "2");
    engine.setCellInput(sheetId, 2, 3, "7");
    engine.setCellInput(sheetId, 2, 5, "outside");
    engine.setCellInput(sheetId, 3, 0, "East");
    engine.setCellInput(sheetId, 3, 1, "Banana");
    engine.setCellInput(sheetId, 3, 2, "5");
    engine.setCellInput(sheetId, 3, 3, "9");
    engine.setCellInput(sheetId, 4, 0, "West");
    engine.setCellInput(sheetId, 4, 1, "Coffee");
    engine.setCellInput(sheetId, 4, 2, "3");
    engine.setCellInput(sheetId, 4, 3, "11");
    engine.setCellInput(sheetId, 5, 0, "East");
    engine.setCellInput(sheetId, 5, 1, "Apricot");
    engine.setCellInput(sheetId, 5, 2, "5");
    engine.setCellInput(sheetId, 5, 3, "13");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 5, col: 3 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();
    expect(engine.setTableTotalRow(table!.id, true)).not.toBeNull();
    expect(engine.setTableColumnTotal(table!.id, 3, "sum")).not.toBeNull();
    expect(engine.setFilterTargetColumnCriterion(
      { kind: "table", sheetId, tableId: table!.id },
      2,
      { type: "greaterThanOrEqual", value: 2 },
    )).toBe(true);

    const result = engine.sortTableByColumns(table!.id, [
      { columnIndex: 0, order: "asc" },
      { columnIndex: 2, order: "desc" },
    ]);

    expect(result).toMatchObject({
      rowOrderChanged: true,
      sortStateChanged: true,
      sortKeys: [
        { columnIndex: 0, order: "asc" },
        { columnIndex: 2, order: "desc" },
      ],
      table: {
        filter: {
          sort: { kind: "value", col: 0, order: "asc" },
        },
      },
    });
    expect(
      [1, 2, 3, 4, 5].map((row) => [
        engine.getCellData(sheetId, row, 0)?.input,
        engine.getCellData(sheetId, row, 1)?.input,
        engine.getCellData(sheetId, row, 2)?.input,
        engine.getCellData(sheetId, row, 3)?.input,
      ]),
    ).toEqual([
      ["East", "Banana", "5", "9"],
      ["East", "Apricot", "5", "13"],
      ["East", "Pear", "2", "7"],
      ["West", "Coffee", "3", "11"],
      ["West", "Tea", "1", "5"],
    ]);
    expect(engine.getCellData(sheetId, 2, 5)?.input).toBe("outside");
    expect(engine.getCellData(sheetId, 6, 0)?.input).toBe("Total");
    expect(engine.getCellData(sheetId, 6, 3)?.input).toBe("=SUBTOTAL(109,[Price])");
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 5: true });
    expect(cellValue(engine, sheetId, 6, 3)).toBe(40);

    expect(engine.sortTableByColumns(table!.id, [
      { columnIndex: 0, order: "asc" },
      { columnIndex: 2, order: "desc" },
    ])).toBeNull();
  });

  it("inserts and deletes table columns while keeping metadata aligned", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 1, "Product");
    engine.setCellInput(sheetId, 0, 2, "Qty");
    engine.setCellInput(sheetId, 0, 3, "Price");
    engine.setCellInput(sheetId, 0, 4, "Amount");
    engine.setCellInput(sheetId, 1, 1, "Tea");
    engine.setCellInput(sheetId, 1, 2, "2");
    engine.setCellInput(sheetId, 1, 3, "5");
    engine.setCellInput(sheetId, 2, 1, "Coffee");
    engine.setCellInput(sheetId, 2, 2, "3");
    engine.setCellInput(sheetId, 2, 3, "7");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 1 },
      bottomRight: { row: 2, col: 4 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();

    engine.setCellInput(sheetId, 1, 4, "=[@Qty]*[@Price]");
    expect(engine.setTableTotalRow(table!.id, true)).not.toBeNull();
    expect(engine.setTableColumnTotal(table!.id, 3, "sum")).not.toBeNull();
    expect(cellValue(engine, sheetId, 1, 4)).toBe(10);
    expect(cellValue(engine, sheetId, 3, 4)).toBe(31);

    const inserted = engine.insertTableColumns(table!.id, 1);
    expect(inserted).toMatchObject({
      range: {
        start: { row: 0, col: 1 },
        end: { row: 3, col: 5 },
      },
      showTotals: true,
    });
    expect(engine.getTable(table!.id)?.columns.map((column) => column.name)).toEqual([
      "Product",
      "Column2",
      "Qty",
      "Price",
      "Amount",
    ]);
    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("Column2");
    expect(engine.getCellData(sheetId, 1, 5)?.input).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 2, 5)?.input).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 3, 5)?.input).toBe("=SUBTOTAL(109,[Amount])");
    expect(cellValue(engine, sheetId, 1, 5)).toBe(10);
    expect(cellValue(engine, sheetId, 3, 5)).toBe(31);

    const deleted = engine.deleteTableColumns(table!.id, 1);
    expect(deleted).toMatchObject({
      range: {
        start: { row: 0, col: 1 },
        end: { row: 3, col: 4 },
      },
    });
    expect(engine.getTable(table!.id)?.columns.map((column) => column.name)).toEqual([
      "Product",
      "Qty",
      "Price",
      "Amount",
    ]);
    expect(engine.getCellData(sheetId, 1, 4)?.input).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 3, 4)?.input).toBe("=SUBTOTAL(109,[Amount])");
    expect(cellValue(engine, sheetId, 3, 4)).toBe(31);
  });

  it("deletes table columns while shifting table filters and totals", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 1, "Product");
    engine.setCellInput(sheetId, 0, 2, "Qty");
    engine.setCellInput(sheetId, 0, 3, "Price");
    engine.setCellInput(sheetId, 1, 1, "Tea");
    engine.setCellInput(sheetId, 1, 2, "2");
    engine.setCellInput(sheetId, 1, 3, "5");
    engine.setCellInput(sheetId, 2, 1, "Coffee");
    engine.setCellInput(sheetId, 2, 2, "3");
    engine.setCellInput(sheetId, 2, 3, "7");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 1 },
      bottomRight: { row: 2, col: 3 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();
    expect(engine.setTableTotalRow(table!.id, true)).not.toBeNull();
    expect(engine.setTableColumnTotal(table!.id, 2, "sum")).not.toBeNull();
    expect(engine.setFilterTargetColumnCriterion(
      { kind: "table", sheetId, tableId: table!.id },
      2,
      { type: "equals", value: 2 },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true });

    const deleted = engine.deleteTableColumns(table!.id, 0);
    expect(deleted).toMatchObject({
      range: {
        start: { row: 0, col: 1 },
        end: { row: 3, col: 2 },
      },
      showTotals: true,
    });
    const nextTable = engine.getTable(table!.id);
    expect(nextTable?.columns.map((column) => column.name)).toEqual(["Qty", "Price"]);
    expect(nextTable?.filter?.criteria[1]).toEqual({ type: "equals", value: 2 });
    expect(engine.getCellData(sheetId, 3, 1)?.input).toBe("Total");
    expect(engine.getCellData(sheetId, 3, 2)?.input).toBe("=SUBTOTAL(109,[Price])");
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true });
    expect(engine.deleteTableColumns(table!.id, 0, 2)).toBeNull();
  });

  it("turns structured references to deleted table columns into explicit ref errors", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 0, 2, "Price");
    engine.setCellInput(sheetId, 0, 3, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 1, 2, "5");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "3");
    engine.setCellInput(sheetId, 2, 2, "7");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 3 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();

    engine.setCellInput(sheetId, 1, 3, "=[@Qty]*[@Price]");
    engine.setCellInput(sheetId, 0, 7, "=SUM(SalesData[Qty])");
    engine.setCellInput(sheetId, 1, 7, "=SalesData[[#Headers],[Qty]]");
    engine.setCellInput(sheetId, 2, 7, "=SUM(SalesData[Price])");
    expect(cellValue(engine, sheetId, 0, 7)).toBe(5);
    expect(cellValue(engine, sheetId, 2, 7)).toBe(12);

    expect(engine.deleteTableColumns(table!.id, 1)).not.toBeNull();

    expect(engine.getTable(table!.id)?.columns.map((column) => column.name)).toEqual([
      "Product",
      "Price",
      "Amount",
    ]);
    expect(engine.getTable(table!.id)?.columns[2]?.calculatedFormula).toBe("=#REF!*[@Price]");
    expect(engine.getCellData(sheetId, 1, 2)?.input).toBe("=#REF!*[@Price]");
    expect(cellErrorType(engine, sheetId, 1, 2)).toBe(ErrorType.REF);

    expect(engine.getCellData(sheetId, 0, 6)?.input).toBe("=SUM(#REF!)");
    expect(engine.getCellData(sheetId, 1, 6)?.input).toBe("=#REF!");
    expect(engine.getCellData(sheetId, 2, 6)?.input).toBe("=SUM(SalesData[Price])");
    expect(cellErrorType(engine, sheetId, 0, 6)).toBe(ErrorType.REF);
    expect(cellErrorType(engine, sheetId, 1, 6)).toBe(ErrorType.REF);
    expect(cellValue(engine, sheetId, 2, 6)).toBe(12);

    engine.setCellInput(sheetId, 0, 1, "Qty");
    expect(engine.getCellData(sheetId, 0, 6)?.input).toBe("=SUM(#REF!)");
    expect(cellErrorType(engine, sheetId, 0, 6)).toBe(ErrorType.REF);
  });

  it("rejects invalid and overlapping table resize ranges", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    const first = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, { name: "Orders" });
    const second = engine.createTableFromRange(sheetId, {
      topLeft: { row: 3, col: 0 },
      bottomRight: { row: 4, col: 1 },
    }, { name: "Archive" });
    expect(first).not.toBeNull();
    expect(second).not.toBeNull();

    expect(engine.resizeTable(first!.id, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 0 },
    })).toBeNull();
    expect(engine.resizeTable(first!.id, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 20, col: 0 },
    })).toBeNull();
    expect(engine.getTable(first!.id)?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });
  });

  it("clears filtered rows when table resize drops the final active filter", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 0, 2, "Region");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 1, 2, "West");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "20");
    engine.setCellInput(sheetId, 2, 2, "East");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 2 },
    });
    expect(table).not.toBeNull();
    expect(engine.setFilterTargetColumnCriterion(
      { kind: "table", sheetId, tableId: table!.id },
      2,
      { type: "equals", value: "West" },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true });

    expect(engine.resizeTable(table!.id, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 1 },
    })?.filter).toBeUndefined();
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({});
  });

  it("persists and snapshots table metadata with the document", () => {
    const harness = createPersistedWorkbookHarness();
    const engine = createWorkbook({ persistence: harness.persistence });
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 1 },
    }, { name: "SalesData" });

    expect(table).not.toBeNull();
    expect(harness.persistedState?.tables?.[table!.id]).toMatchObject({
      name: "SalesData",
      sheetId,
    });

    expect(engine.setFilterTargetColumnCriterion(
      { kind: "table", sheetId, tableId: table!.id },
      0,
      { type: "equals", value: "Tea" },
    )).toBe(true);
    const filteredTable = engine.getTable(table!.id)!;
    expect(harness.persistedState?.tables?.[table!.id].filter?.criteria[0]).toEqual({
      type: "equals",
      value: "Tea",
    });

    const snapshot = engine.createDocumentSnapshot();
    const checkpoint = engine.captureDocumentHistoryCheckpoint();
    expect(snapshot.tables[table!.id]).toEqual(filteredTable);

    expect(engine.renameTable(table!.id, "RenamedSales")).toBe(true);
    expect(engine.restoreHistoryCheckpoint(checkpoint)).toBe(true);
    expect(engine.getTable("SalesData")).toEqual(filteredTable);
    expect(engine.getTable("RenamedSales")).toBeUndefined();

    const restoredEngine = createWorkbook({ persistence: harness.persistence });
    expect(restoredEngine.getTable("SalesData")).toMatchObject({
      id: table!.id,
      name: "SalesData",
      columns: [
        { name: "Product", index: 0 },
        { name: "Amount", index: 1 },
      ],
      filter: {
        criteria: {
          0: { type: "equals", value: "Tea" },
        },
      },
    });
  });

  it("rewrites same-sheet formulas during row inserts", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 1, 0, "=A1+5");

    expect(engine.insertRows(sheetId, 0)).toBe(true);

    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("10");
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("=A2+5");
    expect(cellValue(engine, sheetId, 2, 0)).toBe(15);
  });

  it("rewrites canonical formulas during row inserts in decimal-comma workbooks", () => {
    const engine = createWorkbook({ locale: "fr-FR", decimalSeparator: "," });
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 1, 0, "20");
    engine.setCellInput(sheetId, 2, 0, "=SOMME(A1;A2)");

    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("=SUM(A1,A2)");
    expect(engine.insertRows(sheetId, 1)).toBe(true);

    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("=SUM(A1,A3)");
    expect(cellValue(engine, sheetId, 3, 0)).toBe(30);
  });

  it("rewrites canonical formulas during row deletes in decimal-comma workbooks", () => {
    const engine = createWorkbook({ locale: "fr-FR", decimalSeparator: "," });
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 1, 0, "20");
    engine.setCellInput(sheetId, 2, 0, "30");
    engine.setCellInput(sheetId, 3, 0, "=SOMME(A1;A3)");

    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("=SUM(A1,A3)");
    expect(engine.deleteRows(sheetId, 1)).toBe(true);

    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("=SUM(A1,A2)");
    expect(cellValue(engine, sheetId, 2, 0)).toBe(40);
  });

  it("rewrites sheet-qualified formulas when a referenced sheet is renamed", () => {
    const engine = createWorkbook();
    const sourceSheetId = firstSheetId(engine);
    const formulaSheetId = engine.addSheet();

    engine.setCellInput(sourceSheetId, 0, 0, "100");
    engine.setCellInput(formulaSheetId, 0, 0, "=Sheet1!A1");

    expect(engine.renameSheet(sourceSheetId, "Input Data")).toBe(true);

    const cell = engine.getCellData(formulaSheetId, 0, 0);
    expect(cell?.input).toBe("='Input Data'!A1");
    expect(unwrapCellValue(cell?.value ?? null)).toBe(100);
  });

  it("renames named-range formulas, validation sources, and chart sources together", () => {
    const engine = createWorkbook();
    const sourceSheetId = firstSheetId(engine);
    const formulaSheetId = engine.addSheet();
    engine.setCellInput(sourceSheetId, 0, 0, "10");
    engine.setCellInput(sourceSheetId, 1, 0, "20");
    expect(engine.defineNamedRange("Choices", {
      sheetId: sourceSheetId,
      start: { row: 0, col: 0 },
      end: { row: 1, col: 0 },
    })).toBe(true);
    engine.setCellInput(formulaSheetId, 0, 0, "=SUM(Choices)");
    const chart = engine.createChartSheetObject(formulaSheetId, {
      anchor: { cell: { row: 2, col: 0 } },
      chart: {
        source: {
          kind: "namedRange",
          name: "Choices",
          orientation: "columns",
        },
      },
    });

    expect(unwrapCellValue(engine.getCellData(formulaSheetId, 0, 0)?.value ?? null)).toBe(30);
    expect(engine.renameNamedRange("Choices", "RenamedChoices")).toBe(true);
    expect(engine.getCellData(formulaSheetId, 0, 0)?.input).toBe("=SUM(RenamedChoices)");
    expect(unwrapCellValue(engine.getCellData(formulaSheetId, 0, 0)?.value ?? null)).toBe(30);
    expect(engine.getSheetObject(chart!.id)?.chart?.source).toMatchObject({
      kind: "namedRange",
      name: "RenamedChoices",
    });
    expect(engine.getResolvedChartData(chart!.id)?.source).toMatchObject({
      kind: "namedRange",
      name: "RenamedChoices",
    });
  });

  it("renames named-range references in table metadata and conditional formats", () => {
    let engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    engine.setCellInput(sheetId, 0, 2, "5");
    expect(engine.defineNamedRange("Limit", {
      sheetId,
      start: { row: 0, col: 2 },
      end: { row: 0, col: 2 },
    })).toBe(true);

    engine.setCellInput(sheetId, 0, 0, "Input");
    engine.setCellInput(sheetId, 0, 1, "Derived");
    engine.setCellInput(sheetId, 1, 0, "One");
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, { name: "LimitTable" });
    expect(table).not.toBeNull();
    engine.setCellInput(sheetId, 1, 1, "=Limit");
    const document = engine.createWorkbookDocument();
    const tableState = document.tables![table!.id]!;
    tableState.columns[1]!.total = { function: "sum", customFormula: "=Limit" };
    engine = SpreadsheetEngine.fromDocument(document, { persistence: null });
    expect(engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
      condition: { type: "formula", formula: "=Limit>0" },
      format: { bgColor: "#dcfce7" },
    })).toBeTruthy();
    let documentSnapshot = engine.createDocumentSnapshot();
    expect(getEffectiveCellFormat(
      documentSnapshot.sheets[sheetId]!,
      { row: 1, col: 0 },
      undefined,
      { namedRanges: documentSnapshot.namedRanges },
    )).toMatchObject({ bgColor: "#dcfce7" });

    expect(engine.renameNamedRange("Limit", "RenamedLimit")).toBe(true);
    expect(engine.getTable(table!.id)?.columns[1]).toMatchObject({
      calculatedFormula: "=RenamedLimit",
      total: { customFormula: "=RenamedLimit" },
    });
    expect(engine.getState().sheets[sheetId].conditionalFormats?.[0]?.condition).toEqual({
      type: "formula",
      formula: "=RenamedLimit>0",
    });
    documentSnapshot = engine.createDocumentSnapshot();
    expect(getEffectiveCellFormat(
      documentSnapshot.sheets[sheetId]!,
      { row: 1, col: 0 },
      undefined,
      { namedRanges: documentSnapshot.namedRanges },
    )).toMatchObject({ bgColor: "#dcfce7" });

    engine.setCellInput(sheetId, 2, 0, "Two");
    expect(engine.getCellData(sheetId, 2, 1)?.input).toBe("=RenamedLimit");
    expect(unwrapCellValue(engine.getCellData(sheetId, 2, 1)?.value ?? null)).toBe(5);
  });

  it("writes frozen literal values without reparsing formula-like text", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.writeCells([{
      kind: "literal-value",
      sheetId,
      row: 0,
      col: 0,
      input: "=North",
      value: "=North",
      source: { kind: "text" },
      format: { bold: true },
    }]);

    expect(engine.getCellData(sheetId, 0, 0)).toMatchObject({
      input: "'=North",
      value: "=North",
      source: { kind: "text" },
      format: { bold: true },
    });
  });

  it("rewrites conditional format ranges and formulas during row inserts", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 1, 1, "Done");
    engine.setCellInput(sheetId, 2, 1, "Todo");
    engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 2, col: 0 } }],
      condition: {
        type: "formula",
        formula: '=$B2="Done"',
      },
      format: { bgColor: "#fce8e6" },
    });

    expect(engine.insertRows(sheetId, 0)).toBe(true);

    expect(engine.getState().sheets[sheetId].conditionalFormats?.[0]).toMatchObject({
      ranges: [{ start: { row: 2, col: 0 }, end: { row: 3, col: 0 } }],
      condition: {
        type: "formula",
        formula: '=$B3="Done"',
      },
      format: { bgColor: "#fce8e6" },
    });
  });
});
