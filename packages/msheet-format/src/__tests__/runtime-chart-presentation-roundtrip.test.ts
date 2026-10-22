import {expect, it} from "vitest";
import {createWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";

it("round-trips populated nested chart presentation fields", async () => {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  const sheetId = "sheet-1";
  async function commit(command: WorkbookCommand) {const result = await runtime.execute(command); expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});}
  try {
    await commit({kind: "cells.write", sheetId, writes: [["Quarter", "Revenue"], ["Q1", "10"], ["Q2", "20"]]
      .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    const text = {bold: true, italic: true, color: "#123456", fontFamily: "Arial", fontSize: 14};
    const fill = {color: "#abcdef", transparency: 0.25};
    const line = {color: "#654321", transparency: 0.3, width: 2.5, dash: "dashDot" as const};
    const presentation = {
      titleOptions: {position: "overlay" as const, source: {sheetId, cell: {row: 0, col: 1}}, style: text},
      legend: {position: "topRight" as const, overlay: true, style: text},
      dataLabels: true,
      dataLabelOptions: {position: "center" as const, numberFormat: "0.00", separator: " / ",
        showCategoryName: true, showLegendKey: true, showPercentage: false, showSeriesName: true, showValue: true, style: text},
      style: {chartArea: {fill, line}, plotArea: {fill: {color: "#ffffff", transparency: 0.1}, line}},
      dataOptions: {blankCellMode: "connect" as const, includeHiddenRows: false, includeHiddenColumns: false, includeFilteredRows: false},
      axes: {primaryValue: {axisType: "value" as const, crossesAt: 2, labelRotation: 15, logarithmic: true, logBase: 10,
        majorGridlines: {line}, minorGridlines: {line}, majorUnit: 10, minorUnit: 2, minimum: 1, maximum: 100,
        numberFormat: "0.0", position: "right" as const, reverse: true,
        title: {text: "Amount", source: {sheetId, cell: {row: 0, col: 1}}, style: text}}},
    };
    const seriesStyle = {fill, line, marker: {shape: "diamond" as const, size: 9, fill, line}};
    await commit({kind: "chart.create", definition: {sheetId, name: "Styled", zIndex: 2,
      anchor: {cell: {row: 5, col: 3}, offsetX: 4, offsetY: 6, width: 420, height: 260},
      chart: {type: "line", source: {kind: "range", sheetId, orientation: "columns",
        range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}},
        ...presentation, series: [{sourceLine: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}}, style: seriesStyle}]}}});
    const before = runtime.snapshot(), source = before.document(), adapter = new RuntimeMsheetFormatAdapter({});
    const exported = await adapter.export(source), imported = await adapter.import(exported.bytes);
    expect(exported.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
    const chart = Object.values(imported.document.sheetObjects).find(object => object.kind === "chart")!;
    expect(chart.chart).toMatchObject(presentation);
    expect(chart.chart?.series?.[0].style).toEqual(seriesStyle);
    expect(imported.document).toEqual(source);
    expect(runtime.snapshot()).toBe(before); expect(before.document()).toEqual(source);
  } finally {runtime.dispose();}
});
