import {expectedChartColorExport, expectedThemeExport} from "./fixtures/runtime-adapter-parity";
import {expect, it} from "vitest";
import oracle from "./fixtures/chart-loss-oracle.json";
import {decodeBase64} from "../binary-base64";
import {createWorkbookRuntime, type ChartDefinition} from "@msheet/workbook-runtime";
import {readOoxmlArchive} from "@msheet/ooxml";
import {serializeRuntimeXlsxWorkbook} from "../runtime";
import {parseXlsxWorkbook} from "../index";

const sheetId = "sheet-1";
const range = (col: number) => ({sheetId, range: {start: {row: 1, col}, end: {row: 2, col}}});
const source = {kind: "range" as const, sheetId, orientation: "columns" as const,
  range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}};
const cases: {name: string; chart: NonNullable<ChartDefinition["chart"]>; warning: string; chartCount: number}[] = [
  {name: "nonnumeric Scatter categories", chart: {type: "scatter", source: {...source, range: {...source.range, end: {row: 2, col: 1}}}},
    warning: "A Scatter chart with non-numeric fallback categories was not exported because XLSX requires numeric x-values.", chartCount: 0},
  {name: "missing Bubble Y", chart: {type: "bubble", series: [{xValuesSource: range(1), bubbleSizeSource: range(2)}]},
    warning: "A Bubble chart series without a y-values range was not exported.", chartCount: 0},
  {name: "missing Bubble size", chart: {type: "bubble", series: [{xValuesSource: range(1), valuesSource: range(2)}]},
    warning: "A Bubble chart series without a bubble-size range was not exported.", chartCount: 0},
  {name: "explicit Bubble labels", chart: {type: "bubble", categorySource: range(0),
    series: [{xValuesSource: range(1), valuesSource: range(2), bubbleSizeSource: range(3)}]},
    warning: "Bubble category labels are not represented by the supported XLSX chart model and were omitted during export.", chartCount: 1},
  {name: "extra Pie series", chart: {type: "pie", source},
    warning: "A Pie chart with multiple series was exported using only its first series; Pie charts are single-series.", chartCount: 1},
];

it.each(cases)("matches authored export loss and warnings for $name", async ({name, chart, warning, chartCount}) => {
  expect(oracle.map(item => item.name)).toEqual(cases.map(item => item.name));
  const expected = oracle.find(item => item.name === name)!;
  expect(expected).toMatchObject({name, chart, chartCount});
  const expectedBytes = decodeBase64(expected.base64);
  expect(expectedBytes).not.toBeNull();
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    const rows = [["Category", "X", "Y", "Size"], ["North", "1", "10", "25"], ["South", "2", "20", "100"]];
    const writes = rows.flatMap((values, row) => values.map((input, col) => ({row, col, input})));
    expect((await runtime.execute({kind: "cells.write", sheetId, writes})).status).toBe("committed");
    const definition = {name, sheetId, zIndex: 0, anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 320, height: 220}, chart};
    expect((await runtime.execute({kind: "chart.create", definition})).status).toBe("committed");
    const before = runtime.snapshot(), document = before.document();
    const actual = await serializeRuntimeXlsxWorkbook(document);
    expect(expected.warnings).toEqual([{code: "charts", message: warning, sheetName: "Sheet1"}]);
    expect(actual.warnings).toEqual(expected.warnings);
    const decoded = await parseXlsxWorkbook(actual.bytes), reference = await parseXlsxWorkbook(expectedBytes!);
    expect(decoded.document).toEqual(expectedChartColorExport(expectedThemeExport(reference.document, true), `loss:${name}`));
    expect(decoded.warnings).toEqual(reference.warnings);
    if (chart.type === "pie") expect(Object.values(decoded.document.sheetObjects!)[0].chart?.series).toHaveLength(1);
    const archive = await readOoxmlArchive(actual.bytes);
    expect([...archive.parts.keys()].filter(name => /^xl\/charts\/chart\d+\.xml$/.test(name))).toHaveLength(chartCount);
    expect(runtime.snapshot()).toBe(before);
    expect(Object.values(document.sheetObjects)).toHaveLength(1);
    expect(Object.values(document.sheetObjects)[0]).toMatchObject({name, chart});
  } finally {runtime.dispose();}
});
