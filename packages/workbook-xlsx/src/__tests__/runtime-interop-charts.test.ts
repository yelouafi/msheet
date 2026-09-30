import {expect, it, vi} from "vitest";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook} from "../runtime";
import {parseXlsxWorkbook} from "../index";
import {createInteropChartWorkbook} from "./fixtures/runtime-interop-charts";
vi.mock("@msheet/workbook", () => {throw Error("Chart fixture must use current runtime commands.");});
it("exports all eight external chart families and strictly reloads their combinations and styling", async () => {
  const exported = await createInteropChartWorkbook();
  expect(exported.warnings).toEqual([
    {code: "charts", message: "A Pie chart with multiple series was exported using only its first series; Pie charts are single-series.", sheetName: "Chart Data"},
    {code: "charts", message: "Bubble category labels are not represented by the supported XLSX chart model and were omitted during export.", sheetName: "Chart Data"},
  ]);
  const parsed = await parseXlsxWorkbook(exported.bytes);
  expect(parsed.warnings).toEqual([]);
  const charts = Object.values(parsed.document.sheetObjects!).filter(object => object.kind === "chart").map(object => {
    if (!object.chart) throw Error("Imported chart definition is missing");
    return {...object, chart: object.chart};
  });
  expect(charts.map(object => object.chart.type)).toEqual(["column", "bar", "line", "area", "pie", "doughnut", "scatter", "bubble"]);
  charts.forEach((object, index) => {
    expect(object.anchor).toEqual({cell: {row: index * 13, col: 4}, offsetX: 6, offsetY: 8, width: 420, height: 240});
    expect(object.chart.title).toBe(`${object.chart.type} title`);
    if (object.chart.type !== "scatter" && object.chart.type !== "bubble") expect(object.chart.source, object.chart.type).toEqual({kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 3, col: object.chart.type === "pie" ? 1 : 2}}, orientation: "columns"});
  });
  expect(charts[0]!.chart.series![1]).toMatchObject({valuesSource: {sheetId: "sheet-1", range: {start: {row: 1, col: 2}, end: {row: 3, col: 2}}}, chartType: "line", axisGroup: "secondary"});
  expect(charts[3]!.chart.series![1]).toMatchObject({valuesSource: {sheetId: "sheet-1", range: {start: {row: 1, col: 2}, end: {row: 3, col: 2}}}, chartType: "scatter", axisGroup: "secondary"});
  expect(charts[2]!.chart.axes!.primaryValue).toMatchObject({logarithmic: true, logBase: 10, minimum: 1, maximum: 100, numberFormat: "$0.00"});
  expect(charts[2]!.chart.series![0]!.style).toMatchObject({line: {color: "#2563eb", dash: "dashDot", width: 2.5}, marker: {shape: "diamond", size: 11}});
  for (const object of charts.slice(6)) {
    expect(object.chart.source).toBeUndefined();
    expect(object.chart.series![0]).toMatchObject({
      valuesSource: {sheetId: "sheet-1", range: {start: {row: 1, col: 1}, end: {row: 3, col: 1}}},
      xValuesSource: {sheetId: "sheet-1", range: {start: {row: 1, col: 0}, end: {row: 3, col: 0}}},
    });
  }
  expect(charts[7]!.chart.series![0]!.bubbleSizeSource).toEqual({sheetId: "sheet-1", range: {start: {row: 1, col: 2}, end: {row: 3, col: 2}}});
  const imported = await parseRuntimeXlsxWorkbook(exported.bytes, {}, {time: 1000, randomSeed: 42});
  expect(imported.warnings).toEqual([]);
  const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {expect(loaded.runtime.snapshot().document()).toEqual(imported.document);}
  finally {loaded.runtime.dispose();}
});
