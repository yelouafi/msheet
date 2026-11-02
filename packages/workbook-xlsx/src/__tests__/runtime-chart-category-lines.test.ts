import {numberBackend} from "@msheet/core/numeric";
import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {readOoxmlArchive, writeOoxmlArchive} from "@msheet/ooxml";
import {encodeXlsxCoreWorkbook, type XlsxCoreWorkbookRecord} from "@msheet/xlsx";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";
import {serializeXlsxWorkbook} from "../index";
import {createEmptyCodecDocument} from "./fixtures/codec-empty-document";
const sheetId = "sheet-1", objectId = "object-1";
const range = (r: number, c: number, er = r, ec = c) => ({start: {row: r, col: c}, end: {row: er, col: ec}});
const line = (row: number, id = sheetId) => ({sheetId: id, range: range(row, 0, row, 1)});
const matrix = [["Item", "Value"], ["A", "10"], ["B", "20"], ["C", "30"], ["D", "40"]];
async function chartXml(bytes: Uint8Array) {
  const parts = [...(await readOoxmlArchive(bytes)).parts].filter(([path]) => /^xl\/charts\/chart\d+\.xml$/.test(path));
  expect(parts).toHaveLength(1);
  return new TextDecoder().decode(parts[0][1]);
}
/** Each exported data point's index and fill color. */
const points = (xml: string) => [...xml.matchAll(/<c:dPt>([\s\S]*?)<\/c:dPt>/g)].map(match => [
  Number(match[1].match(/<c:idx val="(\d+)"\/>/)?.[1]), match[1].match(/<a:srgbClr val="([0-9A-F]{6})"/)?.[1]]);

it("exports category styles at their category's point index after an insert and imports them on their lines", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 20}, () => {}), adapter = new RuntimeWorkbookXlsxAdapter({});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: matrix.flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))})).status).toBe("committed");
    expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Pie", zIndex: 1, anchor: {cell: {row: 8, col: 8}, offsetX: 0, offsetY: 0, width: 360, height: 240},
      chart: {type: "pie", source: {kind: "range", sheetId, orientation: "columns", range: range(0, 0, 4, 1)},
        categoryStyles: [{sourceLine: line(2), color: "#112233"}, {sourceLine: line(3), color: "#445566"}]}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 2, count: 1})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 0, input: "X"}, {row: 2, col: 1, input: "50"}]})).status).toBe("committed");
    const exported = await adapter.export(runtime.snapshot().document());
    expect(exported.diagnostics).toEqual([]);
    expect(points(await chartXml(exported.bytes))).toEqual([[0, "4285F4"], [1, "34A853"], [2, "112233"], [3, "445566"], [4, "7E57C2"]]);
    const imported = await adapter.import(exported.bytes);
    expect(imported.diagnostics).toEqual([]);
    const charts = Object.values(imported.document.sheetObjects);
    expect(charts).toHaveLength(1);
    const host = charts[0].sheetId;
    expect(charts[0].chart?.categoryStyles?.map(style => [style.sourceLine, style.color ?? style.fill?.color])).toEqual([
      [line(1, host), "#4285f4"], [line(2, host), "#34a853"], [line(3, host), "#112233"], [line(4, host), "#445566"], [line(5, host), "#7e57c2"],
    ]);
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    const styles = charts[0].chart!.categoryStyles!;
    expect(loaded.runtime.snapshot().chartData(charts[0].id)?.categories.map(category => [category.text, styles[category.presentationIndex!]?.fill?.color]))
      .toEqual([["A", "#4285f4"], ["X", "#34a853"], ["B", "#112233"], ["C", "#445566"], ["D", "#7e57c2"]]);
    loaded.runtime.dispose();
  } finally {runtime.dispose();}
});

it.each([
  ["A: a series added outside the source", {type: "doughnut" as const, series: [{sourceLine: {sheetId, range: range(1, 1, 4, 1)}}, {valuesSource: {sheetId, range: range(10, 3, 13, 3)}}]}],
  ["B: category labels moved to other rows", {categorySource: {sheetId, range: range(10, 0, 13, 0)}}],
  ["C: series values re-pointed to other rows", {series: [{valuesSource: {sheetId, range: range(10, 1, 13, 1)}}]}],
] as [string, object][])("exports source-keyed colors at their category's point (%s)", async (_name, change) => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 20}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [...matrix.flatMap((row, r) => row.map((input, col) => ({row: r, col, input}))),
      ...[10, 11, 12, 13].flatMap(row => [{row, col: 0, input: `L${row}`}, {row, col: 1, input: String(row)}, {row, col: 3, input: String(row)}])]})).status).toBe("committed");
    expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Pie", zIndex: 1, anchor: {cell: {row: 8, col: 8}, offsetX: 0, offsetY: 0, width: 360, height: 240},
      chart: {type: "pie", source: {kind: "range", sheetId, orientation: "columns", range: range(0, 0, 4, 1)},
        categoryStyles: [{sourceLine: line(2), color: "#112233"}, {sourceLine: line(3), color: "#445566"}], ...change} as never}})).status).toBe("committed");
    const exported = await new RuntimeWorkbookXlsxAdapter({}).export(runtime.snapshot().document());
    expect(exported.diagnostics).toEqual([]);
    const colored = points(await chartXml(exported.bytes)).filter(([, color]) => color === "112233" || color === "445566");
    expect(colored).toEqual("type" in change ? [[1, "112233"], [2, "445566"], [1, "112233"], [2, "445566"]] : [[1, "112233"], [2, "445566"]]);
  } finally {runtime.dispose();}
});

it.each(["runtime", "codec"] as const)("%s export drops a dormant category line with a diagnostic", async kind => {
  const chart = {type: "pie" as const, source: {kind: "range" as const, sheetId, orientation: "columns" as const, range: range(0, 0, 4, 1)},
    categoryStyles: [{sourceLine: line(9), color: "#778899"}, {sourceLine: line(1), color: "#112233"}]};
  const definition = {sheetId, name: "Pie", zIndex: 0, anchor: {cell: {row: 8, col: 8}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart};
  let bytes: Uint8Array, diagnostics;
  if (kind === "runtime") {
    const runtime = createWorkbookRuntime({rows: 20, cols: 20}, () => {});
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: matrix.flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))})).status).toBe("committed");
    expect((await runtime.execute({kind: "chart.create", definition})).status).toBe("committed");
    const result = await new RuntimeWorkbookXlsxAdapter({}).export(runtime.snapshot().document());
    bytes = result.bytes; diagnostics = result.diagnostics; runtime.dispose();
  } else {
    const state = createEmptyCodecDocument(), host = state.sheetOrder[0];
    for (const [row, cells] of matrix.entries()) for (const [col, input] of cells.entries())
      state.sheets[host].cells[`${row},${col}`] = {input, value: row && col ? numberBackend.fromNumber(Number(input)) : input};
    state.sheetObjects = {[objectId]: {id: objectId, kind: "chart", ...definition, sheetId: host, chart: {...chart, source: {...chart.source, sheetId: host},
      categoryStyles: chart.categoryStyles.map(style => ({...style, sourceLine: {...style.sourceLine, sheetId: host}}))}}};
    const result = await serializeXlsxWorkbook(state); bytes = result.bytes; diagnostics = result.warnings;
  }
  expect(diagnostics).toEqual([{...(kind === "runtime" ? {severity: "warning"} : {}), code: "charts", sheetName: "Sheet1",
    message: "A chart category style whose category is not in the exported data was not exported."}]);
  const xml = await chartXml(bytes);
  expect(points(xml)).toEqual([[0, "112233"], [1, "34A853"], [2, "FBBC04"], [3, "EA4335"]]);
  expect(xml).not.toContain("778899");
});

function pieWorkbook(valuesStart: number): XlsxCoreWorkbookRecord {
  const value = (row: number, col: number, input: string | number) => ({row, col, value: typeof input === "number" ? {kind: "number" as const, value: input} : {kind: "string" as const, value: input}});
  return {calculationMode: "automatic", dateSystem: "1900", fullCalculationOnLoad: true, styles: [{}], sheets: [{
    cells: [value(0, 0, "Item"), value(0, 1, "Value"), value(1, 0, "A"), value(2, 0, "B"), value(3, 0, "C"), value(1, 1, 10), value(2, 1, 20), value(3, 1, 30), value(4, 1, 40)],
    charts: [{anchor: {row: 0, col: 4, offsetX: 0, offsetY: 0, width: 400, height: 240}, name: "Pie", type: "pie", zIndex: 1,
      source: {sheetIndex: 0, range: range(0, 0, 4, 1), orientation: "columns"},
      series: [{categorySource: {sheetIndex: 0, range: range(1, 0, 3, 0)}, name: "Value", valuesSource: {sheetIndex: 0, range: range(valuesStart, 1, valuesStart + 2, 1)}}],
      categoryStyles: [{fill: {color: "#112233"}}, {}, {fill: {color: "#445566"}}],
      showCategoryAxis: false, showGridlines: false, showLegend: true, showTitle: true, showValueAxis: false}],
    columns: [], frozenColumns: 0, frozenRows: 0, merges: [], name: "Charts", rows: [], showGridlines: true, visibility: "visible"}]};
}

it("imports data-point styles on the line of their label and value cells", async () => {
  const imported = await new RuntimeWorkbookXlsxAdapter({}).import(await writeOoxmlArchive(encodeXlsxCoreWorkbook(pieWorkbook(1))));
  const charts = Object.values(imported.document.sheetObjects);
  expect(charts).toHaveLength(1);
  expect(imported.diagnostics).toEqual([]);
  expect(charts[0].chart?.categoryStyles).toEqual([
    {fill: {color: "#112233"}, sourceLine: {sheetId: charts[0].sheetId, range: range(1, 0, 1, 1)}},
    {fill: {color: "#445566"}, sourceLine: {sheetId: charts[0].sheetId, range: range(3, 0, 3, 1)}},
  ]);
});

it("drops data-point styles whose label and value cells are on different rows with a diagnostic", async () => {
  // Labels cover rows 2-4 while values cover rows 3-5: no point lies on one category line.
  const imported = await new RuntimeWorkbookXlsxAdapter({}).import(await writeOoxmlArchive(encodeXlsxCoreWorkbook(pieWorkbook(2))));
  const charts = Object.values(imported.document.sheetObjects);
  expect(charts).toHaveLength(1);
  expect(charts[0].chart?.source).toBeDefined();
  expect(charts[0].chart?.categoryStyles).toBeUndefined();
  const message = "A chart data-point style whose cells do not form one category line was not imported.";
  // The warning bag reports one diagnostic per sheet and message.
  expect(imported.diagnostics.filter(item => item.message === message)).toEqual([{severity: "warning", code: "charts", sheetName: "Charts", message}]);
});

it("exports a table-sourced pie's colors at their category's point", async () => {
  // Table charts export with explicit series (as after a series edit); implicit table series are not exported.
  const runtime = createWorkbookRuntime({rows: 20, cols: 20}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: matrix.flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId, name: "Data", start: {row: 0, col: 0}, end: {row: 4, col: 1}})).status).toBe("committed");
    expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Pie", zIndex: 1, anchor: {cell: {row: 8, col: 8}, offsetX: 0, offsetY: 0, width: 360, height: 240},
      chart: {type: "pie", source: {kind: "table", tableId: "table-1", orientation: "columns"}, series: [{sourceLine: {sheetId, range: range(1, 1, 4, 1)}}],
        categoryStyles: [{sourceLine: line(2), color: "#112233"}, {sourceLine: line(3), color: "#445566"}]}}})).status).toBe("committed");
    const exported = await new RuntimeWorkbookXlsxAdapter({}).export(runtime.snapshot().document());
    expect(exported.diagnostics.filter(item => item.message.includes("category style"))).toEqual([]);
    expect(points(await chartXml(exported.bytes)).filter(([, color]) => color === "112233" || color === "445566")).toEqual([[1, "112233"], [2, "445566"]]);
  } finally {runtime.dispose();}
});

it("imports one style per category line when several data points map to the same line", async () => {
  const value = (row: number, col: number, input: string | number) => ({row, col, value: typeof input === "number" ? {kind: "number" as const, value: input} : {kind: "string" as const, value: input}});
  const source: XlsxCoreWorkbookRecord = {calculationMode: "automatic", dateSystem: "1900", fullCalculationOnLoad: true, styles: [{}], sheets: [{
    cells: [value(1, 0, "A"), value(1, 1, 10), value(1, 2, 20), value(1, 3, 30)],
    charts: [{anchor: {row: 0, col: 6, offsetX: 0, offsetY: 0, width: 400, height: 240}, name: "Rings", type: "doughnut", zIndex: 1,
      // A one-cell first ring reads as column series, while the second ring runs along row 2:
      // both data points then sit on row 2.
      series: [{categorySource: {sheetIndex: 0, range: range(1, 0, 1, 0)}, name: "Inner", valuesSource: {sheetIndex: 0, range: range(1, 1, 1, 1)}},
        {categorySource: {sheetIndex: 0, range: range(1, 0, 1, 0)}, name: "Outer", valuesSource: {sheetIndex: 0, range: range(1, 2, 1, 3)}}],
      categoryStyles: [{fill: {color: "#112233"}}, {fill: {color: "#445566"}}],
      showCategoryAxis: false, showGridlines: false, showLegend: true, showTitle: true, showValueAxis: false}],
    columns: [], frozenColumns: 0, frozenRows: 0, merges: [], name: "Charts", rows: [], showGridlines: true, visibility: "visible"}]};
  const imported = await new RuntimeWorkbookXlsxAdapter({}).import(await writeOoxmlArchive(encodeXlsxCoreWorkbook(source)));
  const charts = Object.values(imported.document.sheetObjects);
  expect(charts).toHaveLength(1);
  expect(charts[0].chart?.source).toMatchObject({orientation: "columns"});
  expect(charts[0].chart?.categoryStyles).toEqual([{fill: {color: "#112233"}, sourceLine: {sheetId: charts[0].sheetId, range: range(1, 0, 1, 2)}}]);
  const message = "Chart data-point styles that share one category line were imported once.";
  expect(imported.diagnostics.filter(item => item.message === message)).toEqual([{severity: "warning", code: "charts", sheetName: "Charts", message}]);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(imported.document)), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") loaded.runtime.dispose();
});
