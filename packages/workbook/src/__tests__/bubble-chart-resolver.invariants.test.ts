import { describe, expect, it } from "vitest";
import type {
  ChartRangeReference,
  ChartSeriesSpec,
  ResolvedChartData,
} from "@msheet/core/types";
import { SpreadsheetEngine } from "../SpreadsheetEngine";

function createWorkbook(): SpreadsheetEngine {
  return new SpreadsheetEngine({
    persistence: null,
    rows: 30,
    cols: 12,
  });
}

function firstSheetId(engine: SpreadsheetEngine): string {
  return engine.getState().sheetOrder[0]!;
}

function setCells(
  engine: SpreadsheetEngine,
  sheetId: string,
  cells: ReadonlyArray<readonly [row: number, col: number, input: string]>,
): void {
  for (const [row, col, input] of cells) {
    engine.setCellInput(sheetId, row, col, input);
  }
}

function range(
  sheetId: string,
  startRow: number,
  startCol: number,
  endRow: number,
  endCol: number,
): ChartRangeReference {
  return {
    sheetId,
    range: {
      start: { row: startRow, col: startCol },
      end: { row: endRow, col: endCol },
    },
  };
}

function explicitSeries(
  sheetId: string,
  name: string,
  columnOffset = 0,
): ChartSeriesSpec {
  return {
    name,
    xValuesSource: range(sheetId, 0, columnOffset, 2, columnOffset),
    valuesSource: range(sheetId, 0, columnOffset + 1, 2, columnOffset + 1),
    bubbleSizeSource: range(sheetId, 0, columnOffset + 2, 2, columnOffset + 2),
  };
}

function resolvedRoles(data: ResolvedChartData | null) {
  return data?.series.map((series) => ({
    bubbleSizeCells: series.bubbleSizeCells,
    bubbleSizes: series.bubbleSizes,
    sourceIndex: series.sourceIndex,
    valueCells: series.valueCells,
    values: series.values,
    xValueCells: series.xValueCells,
    xValues: series.xValues,
  }));
}

function durableRolePresence(series: ChartSeriesSpec[] | undefined) {
  return series?.map((item) => ({
    size: item.bubbleSizeSource,
    x: item.xValuesSource,
    y: item.valuesSource,
  }));
}

describe("Bubble chart resolver invariants", () => {
  it("does not change resolved roles or values when presentation changes", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setCells(engine, sheetId, [
      [0, 0, "1"], [1, 0, "2"], [2, 0, "3"],
      [0, 1, "10"], [1, 1, "20"], [2, 1, "30"],
      [0, 2, "100"], [1, 2, "200"], [2, 2, "300"],
    ]);
    const series = explicitSeries(sheetId, "Before");
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: { series: [series], type: "bubble" },
    });
    const before = engine.getResolvedChartData(object!.id);

    expect(engine.updateChartSpec(object!.id, {
      dataLabels: true,
      legend: { overlay: true, position: "bottom" },
      series: [{
        ...series,
        axisGroup: "secondary",
        chartType: "scatter",
        color: "#123456",
        name: "After",
        style: {
          fill: { color: "#abcdef", transparency: 25 },
          line: { color: "#654321", width: 2 },
          marker: { shape: "diamond", size: 9 },
        },
      }],
      showLegend: false,
      style: { palette: ["#112233", "#445566"] },
    })).not.toBeNull();

    expect(resolvedRoles(engine.getResolvedChartData(object!.id)))
      .toEqual(resolvedRoles(before));
  });

  it("keeps a cross-sheet series independent when another series is hidden or filtered", () => {
    const engine = createWorkbook();
    const firstId = firstSheetId(engine);
    const secondId = engine.addSheet();
    for (const sheetId of [firstId, secondId]) {
      setCells(engine, sheetId, [
        [0, 0, "1"], [1, 0, "2"], [2, 0, "3"],
        [0, 1, "10"], [1, 1, "20"], [2, 1, "30"],
        [0, 2, "100"], [1, 2, "200"], [2, 2, "300"],
      ]);
    }
    const object = engine.createChartSheetObject(firstId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: {
        dataOptions: {
          includeFilteredRows: false,
          includeHiddenRows: false,
        },
        series: [
          explicitSeries(firstId, "Series A"),
          explicitSeries(secondId, "Series B"),
        ],
        type: "bubble",
      },
    });
    const seriesBBefore = engine.getResolvedChartData(object!.id)?.series[1];

    expect(engine.hideRows(firstId, 1)).toBe(true);
    expect(engine.applyRangeFilter(
      firstId,
      { topLeft: { row: 0, col: 0 }, bottomRight: { row: 2, col: 2 } },
      { 0: { type: "oneOf", values: ["3"] } },
    )).toBe(true);

    const projected = engine.getResolvedChartData(object!.id);
    expect(projected?.categoryIndexes).toEqual([0, 1, 2]);
    expect(projected?.series.find(
      (series) => series.name === "Series A",
    )?.pointIndexes).toEqual([0, 2]);
    expect(projected?.series.find(
      (series) => series.name === "Series B",
    )).toEqual(seriesBBefore);
  });

  it("resolves complete explicit roles when the configured global source is fully hidden", () => {
    const engine = createWorkbook();
    const sourceSheetId = firstSheetId(engine);
    const roleSheetId = engine.addSheet();
    setCells(engine, sourceSheetId, [
      [0, 0, "Label"], [0, 1, "Legacy"],
      [1, 0, "A"], [1, 1, "7"],
      [2, 0, "B"], [2, 1, "8"],
    ]);
    setCells(engine, roleSheetId, [
      [0, 0, "1"], [1, 0, "2"], [2, 0, "3"],
      [0, 1, "10"], [1, 1, "20"], [2, 1, "30"],
      [0, 2, "100"], [1, 2, "200"], [2, 2, "300"],
    ]);
    const object = engine.createChartSheetObject(sourceSheetId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: {
        dataOptions: { includeHiddenColumns: false },
        series: [explicitSeries(roleSheetId, "Explicit")],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
          sheetId: sourceSheetId,
        },
        type: "bubble",
      },
    });

    expect(engine.hideColumns(sourceSheetId, 0, 2)).toBe(true);
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      series: [{
        bubbleSizes: [100, 200, 300],
        name: "Explicit",
        values: [10, 20, 30],
        xValues: [1, 2, 3],
      }],
    });
  });

  it("keeps numeric categories as labels instead of filling a missing X role", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setCells(engine, sheetId, [
      [0, 0, "101"], [1, 0, "102"], [2, 0, "103"],
      [0, 1, "10"], [1, 1, "20"], [2, 1, "30"],
      [0, 2, "100"], [1, 2, "200"], [2, 2, "300"],
    ]);
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: {
        categorySource: range(sheetId, 0, 0, 2, 0),
        series: [{
          name: "Incomplete",
          valuesSource: range(sheetId, 0, 1, 2, 1),
          bubbleSizeSource: range(sheetId, 0, 2, 2, 2),
        }],
        type: "bubble",
      },
    });
    const resolved = engine.getResolvedChartData(object!.id);

    expect(resolved?.categories).toEqual(expect.arrayContaining(["101", "102"]));
    expect(resolved?.series[0]).toMatchObject({
      bubbleSizes: [100, 200, 300],
      values: [10, 20, 30],
    });
    expect(resolved?.series[0]?.xValues).toBeUndefined();
    expect(engine.getSheetObject(object!.id)?.chart?.series?.[0]?.xValuesSource)
      .toBeUndefined();
  });

  it.each([
    {
      missing: "X",
      series: (sheetId: string): ChartSeriesSpec => ({
        name: "Missing X",
        valuesSource: range(sheetId, 0, 1, 2, 1),
        bubbleSizeSource: range(sheetId, 0, 2, 2, 2),
      }),
    },
    {
      missing: "Y",
      series: (sheetId: string): ChartSeriesSpec => ({
        name: "Missing Y",
        xValuesSource: range(sheetId, 0, 0, 2, 0),
        bubbleSizeSource: range(sheetId, 0, 2, 2, 2),
      }),
    },
    {
      missing: "size",
      series: (sheetId: string): ChartSeriesSpec => ({
        name: "Missing size",
        xValuesSource: range(sheetId, 0, 0, 2, 0),
        valuesSource: range(sheetId, 0, 1, 2, 1),
      }),
    },
  ])("keeps a source-less series with a missing $missing role durable", ({ series }) => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setCells(engine, sheetId, [
      [0, 0, "1"], [1, 0, "2"], [2, 0, "3"],
      [0, 1, "10"], [1, 1, "20"], [2, 1, "30"],
      [0, 2, "100"], [1, 2, "200"], [2, 2, "300"],
    ]);
    const expected = series(sheetId);
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: { series: [expected], type: "bubble" },
    });

    engine.getResolvedChartData(object!.id);
    expect(engine.getSheetObject(object!.id)?.chart?.series).toEqual([expected]);
  });

  it("does not add or remove durable role references during workbook resolution", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setCells(engine, sheetId, [
      [0, 0, "1"], [1, 0, "2"], [2, 0, "3"],
      [0, 1, "10"], [1, 1, "20"], [2, 1, "30"],
      [0, 2, "100"], [1, 2, "200"], [2, 2, "300"],
      [0, 3, "4"], [1, 3, "5"], [2, 3, "6"],
      [0, 4, "40"], [1, 4, "50"], [2, 4, "60"],
      [0, 5, "400"], [1, 5, "500"], [2, 5, "600"],
    ]);
    const declared = [
      explicitSeries(sheetId, "Complete", 0),
      {
        name: "Incomplete",
        valuesSource: range(sheetId, 0, 4, 2, 4),
        bubbleSizeSource: range(sheetId, 0, 5, 2, 5),
      },
    ];
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 8 } },
      chart: {
        categorySource: range(sheetId, 0, 3, 2, 3),
        series: declared,
        type: "bubble",
      },
    });
    const before = engine.getSheetObject(object!.id)?.chart?.series;

    engine.getResolvedChartData(object!.id);
    engine.getResolvedChartData(object!.id, {
      includeFilteredRows: false,
      includeHiddenColumns: false,
      includeHiddenRows: false,
    });

    expect(durableRolePresence(engine.getSheetObject(object!.id)?.chart?.series))
      .toEqual(durableRolePresence(before));
  });
});

describe("Bubble chart alignment contract", () => {
  it("infers equivalent Bubble roles from row and column layouts under transpose", () => {
    const engine = createWorkbook();
    const columnSheetId = firstSheetId(engine);
    const rowSheetId = engine.addSheet();
    setCells(engine, columnSheetId, [
      [0, 0, "Label"], [0, 1, "X"], [0, 2, "Y"], [0, 3, "Size"],
      [1, 0, "A"], [1, 1, "1"], [1, 2, "10"], [1, 3, "100"],
      [2, 0, "B"], [2, 1, "2"], [2, 2, "20"], [2, 3, "200"],
    ]);
    setCells(engine, rowSheetId, [
      [0, 0, "Label"], [0, 1, "A"], [0, 2, "B"],
      [1, 0, "X"], [1, 1, "1"], [1, 2, "2"],
      [2, 0, "Y"], [2, 1, "10"], [2, 2, "20"],
      [3, 0, "Size"], [3, 1, "100"], [3, 2, "200"],
    ]);
    const columnChart = engine.createChartSheetObject(columnSheetId, {
      anchor: { cell: { row: 0, col: 6 } },
      chart: {
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 3 } },
          sheetId: columnSheetId,
        },
        type: "bubble",
      },
    });
    const rowChart = engine.createChartSheetObject(rowSheetId, {
      anchor: { cell: { row: 0, col: 6 } },
      chart: {
        source: {
          kind: "range",
          orientation: "rows",
          range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
          sheetId: rowSheetId,
        },
        type: "bubble",
      },
    });

    const project = (data: ResolvedChartData | null) => ({
      categories: data?.categories,
      bubbleSizes: data?.series[0]?.bubbleSizes,
      name: data?.series[0]?.name,
      values: data?.series[0]?.values,
      xValues: data?.series[0]?.xValues,
    });
    expect(project(engine.getResolvedChartData(rowChart!.id)))
      .toEqual(project(engine.getResolvedChartData(columnChart!.id)));
  });

  it("joins mismatched role lengths by logical index without shifting values", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setCells(engine, sheetId, [
      [4, 0, "1"], [5, 0, "2"],
      [0, 1, "10"], [1, 1, "20"], [2, 1, "30"],
      [8, 2, "100"], [9, 2, "200"], [10, 2, "300"],
    ]);
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: {
        dataOptions: { includeHiddenRows: false },
        series: [{
          xValuesSource: range(sheetId, 4, 0, 5, 0),
          valuesSource: range(sheetId, 0, 1, 2, 1),
          bubbleSizeSource: range(sheetId, 8, 2, 10, 2),
        }],
        type: "bubble",
      },
    });

    expect(engine.hideRows(sheetId, 4)).toBe(true);
    expect(engine.getResolvedChartData(object!.id)?.series[0]).toMatchObject({
      bubbleSizes: [200],
      values: [20],
      xValues: [2],
    });
  });

  it("omits a fully hidden first series without suppressing a later visible series", () => {
    const engine = createWorkbook();
    const firstId = firstSheetId(engine);
    const secondId = engine.addSheet();
    for (const sheetId of [firstId, secondId]) {
      setCells(engine, sheetId, [
        [0, 0, "1"], [1, 0, "2"], [2, 0, "3"],
        [0, 1, "10"], [1, 1, "20"], [2, 1, "30"],
        [0, 2, "100"], [1, 2, "200"], [2, 2, "300"],
      ]);
    }
    const object = engine.createChartSheetObject(firstId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: {
        dataOptions: { includeHiddenRows: false },
        series: [
          explicitSeries(firstId, "Hidden"),
          explicitSeries(secondId, "Visible"),
        ],
        type: "bubble",
      },
    });

    for (const rowIndex of [0, 1, 2]) {
      expect(engine.hideRows(firstId, rowIndex)).toBe(true);
    }
    expect(engine.getResolvedChartData(object!.id)?.series).toMatchObject([{
      bubbleSizes: [100, 200, 300],
      name: "Visible",
      values: [10, 20, 30],
      xValues: [1, 2, 3],
    }]);
  });

  it("retains the presentation identity of an explicit series after an earlier one is hidden", () => {
    const engine = createWorkbook();
    const sourceId = firstSheetId(engine);
    const firstId = engine.addSheet();
    const secondId = engine.addSheet();
    setCells(engine, sourceId, [
      [0, 0, "Label"], [0, 1, "X"], [0, 2, "Y"], [0, 3, "Size"],
      [1, 0, "A"], [1, 1, "1"], [1, 2, "10"], [1, 3, "100"],
      [2, 0, "B"], [2, 1, "2"], [2, 2, "20"], [2, 3, "200"],
    ]);
    for (const sheetId of [firstId, secondId]) {
      setCells(engine, sheetId, [
        [0, 0, "1"], [1, 0, "2"], [2, 0, "3"],
        [0, 1, "10"], [1, 1, "20"], [2, 1, "30"],
        [0, 2, "100"], [1, 2, "200"], [2, 2, "300"],
      ]);
    }
    const object = engine.createChartSheetObject(sourceId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: {
        dataOptions: { includeHiddenRows: false },
        series: [
          {
            ...explicitSeries(firstId, "Hidden"),
            sourceIndex: 1,
            style: {
              fill: { color: "#111111" },
              line: { color: "#222222", width: 2 },
              marker: { shape: "square", size: 6 },
            },
          },
          {
            ...explicitSeries(secondId, "Visible"),
            sourceIndex: 1,
            style: {
              fill: { color: "#333333" },
              line: { color: "#444444", width: 4 },
              marker: { shape: "diamond", size: 10 },
            },
          },
        ],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 3 } },
          sheetId: sourceId,
        },
        type: "bubble",
      },
    });

    for (const rowIndex of [0, 1, 2]) {
      expect(engine.hideRows(firstId, rowIndex)).toBe(true);
    }
    expect(engine.getResolvedChartData(object!.id)?.series).toMatchObject([{
      name: "Visible",
      presentationIndex: 1,
      sourceIndex: 1,
      values: [10, 20, 30],
    }]);
  });

  it("distinguishes varying-axis point exclusion from fixed-axis role exclusion", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setCells(engine, sheetId, [
      [0, 0, "1"], [0, 1, "2"], [0, 2, "3"],
      [1, 0, "10"], [1, 1, "20"], [1, 2, "30"],
      [2, 0, "100"], [2, 1, "200"], [2, 2, "300"],
    ]);
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: {
        dataOptions: {
          includeHiddenColumns: false,
          includeHiddenRows: false,
        },
        series: [{
          xValuesSource: range(sheetId, 0, 0, 0, 2),
          valuesSource: range(sheetId, 1, 0, 1, 2),
          bubbleSizeSource: range(sheetId, 2, 0, 2, 2),
        }],
        type: "bubble",
      },
    });

    expect(engine.hideColumns(sheetId, 1)).toBe(true);
    expect(engine.getResolvedChartData(object!.id)?.series[0]).toMatchObject({
      bubbleSizes: [100, 300],
      values: [10, 30],
      xValues: [1, 3],
    });

    expect(engine.showColumns(sheetId, 1)).toBe(true);
    expect(engine.hideRows(sheetId, 0)).toBe(true);
    expect(engine.getResolvedChartData(object!.id)?.series).toEqual([]);
  });
});
