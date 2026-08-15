import { describe, expect, it } from "vitest";
import {
  cloneChartSpec,
  normalizeChartDataSource,
  normalizeChartSpec,
} from "../charts";

describe("chart domain normalization", () => {
  it("retains the PivotChart marker only for a PivotTable result source", () => {
    expect(normalizeChartSpec({
      pivotChart: true,
      source: {
        kind: "pivotTableResult",
        orientation: "columns",
        pivotTableId: "pivot-table-1",
      },
    })).toMatchObject({
      pivotChart: true,
      source: { kind: "pivotTableResult", pivotTableId: "pivot-table-1" },
    });
    expect(normalizeChartSpec({
      pivotChart: true,
      source: {
        kind: "range",
        orientation: "columns",
        range: { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
        sheetId: "sheet-1",
      },
    }).pivotChart).toBeUndefined();
  });

  it("normalizes durable table, named-range, and PivotTable-result sources", () => {
    expect(normalizeChartDataSource({
      kind: "table",
      tableId: " table_1 ",
      columnIds: [" column_2 ", "column_1", "column_2", ""],
      includeTotals: true,
      orientation: "rows",
    })).toEqual({
      kind: "table",
      tableId: "table_1",
      columnIds: ["column_2", "column_1"],
      includeTotals: true,
      orientation: "rows",
    });

    expect(normalizeChartDataSource({
      kind: "namedRange",
      name: " SalesData ",
      orientation: "columns",
    })).toEqual({
      kind: "namedRange",
      name: "SalesData",
      orientation: "columns",
    });

    expect(normalizeChartDataSource({
      kind: "pivotTableResult",
      pivotTableId: " pivot-table-1 ",
      orientation: "rows",
    })).toEqual({
      kind: "pivotTableResult",
      pivotTableId: "pivot-table-1",
      orientation: "rows",
    });
  });

  it("normalizes independent series references and structured chart options", () => {
    const spec = normalizeChartSpec({
      axes: {
        primaryValue: {
          labelRotation: 120,
          logarithmic: true,
          logBase: 10,
          maximum: 500,
          minimum: 0,
          numberFormat: " $#,##0 ",
          title: {
            style: { bold: true, color: "#ABC", fontSize: 13 },
            text: " Revenue ",
          },
        },
      },
      dataLabelOptions: {
        position: "outsideEnd",
        separator: "\n",
        showCategoryName: true,
        showValue: true,
      },
      dataOptions: {
        blankCellMode: "connect",
        includeFilteredRows: false,
        includeHiddenColumns: false,
      },
      legend: {
        overlay: true,
        position: "right",
      },
      series: [{
        axisGroup: "secondary",
        bubbleSizeSource: {
          range: { start: { row: 1, col: 4 }, end: { row: 3, col: 4 } },
          sheetId: "sheet-1",
        },
        chartType: "line",
        sourceIndex: 0,
        style: {
          fill: { color: "#123", transparency: 0.25 },
          line: { color: "#456", dash: "dashDot", width: 2 },
          marker: { shape: "diamond", size: 8 },
        },
        xValuesSource: {
          range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
          sheetId: "sheet-1",
        },
      }],
      showTitle: false,
      style: {
        palette: ["#ABC", "invalid", "#123456"],
      },
      titleOptions: {
        position: "overlay",
        source: { cell: { row: 0, col: 1 }, sheetId: "sheet-1" },
      },
    });

    expect(spec).toMatchObject({
      axes: {
        primaryValue: {
          labelRotation: 90,
          logarithmic: true,
          logBase: 10,
          maximum: 500,
          minimum: 0,
          numberFormat: "$#,##0",
          title: {
            style: { bold: true, color: "#aabbcc", fontSize: 13 },
            text: "Revenue",
          },
        },
      },
      dataLabelOptions: {
        position: "outsideEnd",
        separator: "\n",
        showCategoryName: true,
        showValue: true,
      },
      dataOptions: {
        blankCellMode: "connect",
        includeFilteredRows: false,
        includeHiddenColumns: false,
      },
      legend: { overlay: true, position: "right" },
      series: [{
        axisGroup: "secondary",
        chartType: "line",
        sourceIndex: 0,
        style: {
          fill: { color: "#112233", transparency: 0.25 },
          line: { color: "#445566", dash: "dashDot", width: 2 },
          marker: { shape: "diamond", size: 8 },
        },
      }],
      showTitle: false,
      style: {
        palette: ["#aabbcc", "#123456"],
      },
      titleOptions: {
        position: "overlay",
        source: { cell: { row: 0, col: 1 }, sheetId: "sheet-1" },
      },
    });
    expect(spec.series?.[0]?.xValuesSource?.range).toEqual({
      start: { row: 1, col: 0 },
      end: { row: 3, col: 0 },
    });
    expect(spec.series?.[0]?.bubbleSizeSource?.range).toEqual({
      start: { row: 1, col: 4 },
      end: { row: 3, col: 4 },
    });
  });

  it("deep-clones structured chart state while retaining legacy defaults", () => {
    const original = normalizeChartSpec({
      source: {
        kind: "namedRange",
        name: "Sales",
        orientation: "columns",
      },
      style: {
        chartArea: { fill: { color: "#fff" } },
        palette: ["#123456"],
      },
    });
    const cloned = cloneChartSpec(original)!;

    cloned.style!.palette![0] = "#ffffff";
    cloned.style!.chartArea!.fill!.color = "#000000";

    expect(original.style).toEqual({
      chartArea: { fill: { color: "#ffffff" } },
      palette: ["#123456"],
    });
    expect(original).toMatchObject({
      dataLabels: false,
      showCategoryAxis: true,
      showGridlines: true,
      showLegend: true,
      showTitle: true,
      showValueAxis: true,
      type: "column",
    });
  });
});
