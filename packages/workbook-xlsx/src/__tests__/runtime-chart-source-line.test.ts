import {numberBackend} from "@msheet/core/numeric";
import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {readOoxmlArchive} from "@msheet/ooxml";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";
import {serializeXlsxWorkbook} from "../index";
import {createEmptyCodecDocument} from "./fixtures/codec-empty-document";
const sheetId = "sheet-1";
const range = (r: number, c: number, er = r, ec = c) => ({start: {row: r, col: c}, end: {row: er, col: ec}});
const line = (col: number) => ({sheetId, range: range(1, col, 3, col)});
async function xml(bytes: Uint8Array) {
  const parts = [...(await readOoxmlArchive(bytes)).parts].filter(([path]) => /^xl\/charts\/chart\d+\.xml$/.test(path));
  expect(parts).toHaveLength(1);
  return new TextDecoder().decode(parts[0][1]);
}
it("exports projected source lines as original value and title cells after insertion", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 20}, () => {}), adapter = new RuntimeWorkbookXlsxAdapter({});
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [["Month", "Sales", "Costs", "Profit"], ["Jan", "10", "4", "6"], ["Feb", "20", "6", "14"], ["Mar", "30", "8", "22"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))})).status).toBe("committed");
  expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 1,
    anchor: {cell: {row: 8, col: 8}, offsetX: 0, offsetY: 0, width: 360, height: 240},
    chart: {type: "column", source: {kind: "range", sheetId, orientation: "columns", range: range(0, 0, 3, 3)},
      series: [{sourceLine: line(1), name: "Revenue"}, {sourceLine: line(3)}, {sourceLine: line(2)}]}}})).status).toBe("committed");
  expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "insert", index: 2, count: 1})).status).toBe("committed");
  const exported = await adapter.export(runtime.snapshot().document()), chart = await xml(exported.bytes);
  expect(exported.diagnostics).toEqual([]);
  const series = [...chart.matchAll(/<c:ser>([\s\S]*?)<\/c:ser>/g)].map(match => match[1]);
  expect(series).toHaveLength(3);
  expect(series.map(item => item.match(/<c:val>[\s\S]*?<c:f>(.*?)<\/c:f>/)?.[1])).toEqual(["'Sheet1'!$B$2:$B$4", "'Sheet1'!$E$2:$E$4", "'Sheet1'!$D$2:$D$4"]);
  expect(series.map(item => {const tx = item.match(/<c:tx>([\s\S]*?)<\/c:tx>/)?.[1]; return tx?.match(/<c:f>(.*?)<\/c:f>/)?.[1] ?? tx?.match(/<c:v>(.*?)<\/c:v>/)?.[1];})).toEqual(["Revenue", "'Sheet1'!$E$1", "'Sheet1'!$D$1"]);
  const imported = await adapter.import(exported.bytes), loaded = loadWorkbookRuntime(imported.document, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  const charts = Object.values(imported.document.sheetObjects);
  expect(charts).toHaveLength(1);
  expect(loaded.runtime.snapshot().chartData(charts[0].id)?.series.map(item => [item.name, item.points.map(point => point.y.numericValue)]))
    .toEqual([["Revenue", [10, 20, 30]], ["Profit", [6, 14, 22]], ["Costs", [4, 6, 8]]]);
  // Ordinary import authors explicit vectors; it never creates indexed entries (owner decision H).
  expect(charts[0].chart?.series?.map(item => [item.sourceLine, item.sourceIndex, item.valuesSource])).toEqual([
    [undefined, undefined, line(1)], [undefined, undefined, line(4)], [undefined, undefined, line(3)],
  ]);
  loaded.runtime.dispose(); runtime.dispose();
});
it.each(["runtime", "codec"] as const)("%s export skips unresolved lines with a diagnostic and no empty series", async kind => {
  const state = createEmptyCodecDocument();
  const definition = {sheetId, name: "Chart", zIndex: 0, anchor: {cell: {row: 8, col: 8}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {type: "column" as const, source: {kind: "range" as const, sheetId, orientation: "columns" as const, range: range(0, 0, 3, 1)},
      series: [{sourceLine: line(9), name: "Dormant"}, {sourceLine: line(1)}]}};
  const matrix = [["Month", "Sales"], ["Jan", "10"], ["Feb", "20"], ["Mar", "30"]];
  let bytes: Uint8Array, diagnostics;
  if (kind === "runtime") {
    const runtime = createWorkbookRuntime({rows: 20, cols: 20}, () => {});
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: matrix.flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))})).status).toBe("committed");
    expect((await runtime.execute({kind: "chart.create", definition})).status).toBe("committed");
    const result = await new RuntimeWorkbookXlsxAdapter({}).export(runtime.snapshot().document());
    bytes = result.bytes; diagnostics = result.diagnostics; runtime.dispose();
  } else {
    for (const [row, cells] of matrix.entries()) for (const [col, input] of cells.entries())
      state.sheets[state.sheetOrder[0]].cells[`${row},${col}`] = {input, value: row && col ? numberBackend.fromNumber(Number(input)) : input};
    state.sheetObjects = {"object-1": {id: "object-1", kind: "chart", ...definition, sheetId: state.sheetOrder[0], chart: {...definition.chart, source: {...definition.chart.source, sheetId: state.sheetOrder[0]}, series: definition.chart.series.map(spec => ({...spec, sourceLine: {...spec.sourceLine, sheetId: state.sheetOrder[0]}}))}}};
    const result = await serializeXlsxWorkbook(state); bytes = result.bytes; diagnostics = result.warnings;
  }
  expect(diagnostics).toEqual([{...(kind === "runtime" ? {severity: "warning"} : {}), code: "charts", sheetName: "Sheet1", message: "An unresolved chart source line was not exported."}]);
  const chart = await xml(bytes), series = [...chart.matchAll(/<c:ser>([\s\S]*?)<\/c:ser>/g)];
  expect(series).toHaveLength(1);
  expect(series[0][1]).toContain("<c:f>'Sheet1'!$B$2:$B$4</c:f>");
  expect(chart).not.toContain("Dormant");
});

it("does not promote a later resolved Pie line into a dormant first slot", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 20}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [["Month", "Sales", "Costs"], ["Jan", "10", "4"], ["Feb", "20", "6"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))})).status).toBe("committed");
  expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Pie", zIndex: 1,
    anchor: {cell: {row: 8, col: 8}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {type: "pie",
      source: {kind: "range", sheetId, orientation: "columns", range: range(0, 0, 2, 2)},
      series: [{sourceLine: line(9), name: "Dormant"}, {sourceLine: line(2), name: "Costs"}]}}})).status).toBe("committed");
  expect(runtime.snapshot().chartData("object-1")).toBeNull();
  const exported = await new RuntimeWorkbookXlsxAdapter({}).export(runtime.snapshot().document());
  const parts = [...(await readOoxmlArchive(exported.bytes)).parts].filter(([path]) => /^xl\/charts\/chart\d+\.xml$/.test(path));
  expect(parts).toHaveLength(0);
  expect(parts.flatMap(([, bytes]) => [...new TextDecoder().decode(bytes).matchAll(/<c:ser>([\s\S]*?)<\/c:ser>/g)])).toEqual([]);
  expect(exported.diagnostics).toEqual([
    {severity: "warning", code: "charts", sheetName: "Sheet1", message: "An unresolved chart source line was not exported."},
    {severity: "warning", code: "charts", sheetName: "Sheet1", message: "An empty chart was not exported."},
  ]);
  runtime.dispose();
});

it("direct codec skips a line with no points on its sheet beside a resolved candidate", async () => {
  const state = createEmptyCodecDocument(), host = state.sheetOrder[0];
  state.sheets.other = {...structuredClone(state.sheets[host]), id: "other", name: "Other"};
  state.sheetOrder.push("other");
  const matrix = [["Month", "Sales", "Costs"], ["Jan", "10", "4"], ["Feb", "20", "6"]];
  for (const [row, cells] of matrix.entries()) for (const [col, input] of cells.entries())
    state.sheets[host].cells[`${row},${col}`] = {input, value: row && col ? numberBackend.fromNumber(Number(input)) : input};
  state.sheetObjects = {"object-1": {id: "object-1", kind: "chart", sheetId: host, name: "Chart", zIndex: 0,
    anchor: {cell: {row: 8, col: 8}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {type: "column",
      source: {kind: "range", sheetId: host, orientation: "columns", range: range(0, 0, 2, 2)}, series: [
        {sourceLine: {sheetId: "other", range: range(1, 1, 2, 1)}, name: "Dormant"},
        {sourceLine: {sheetId: host, range: range(1, 2, 2, 2)}},
      ]}}};
  const result = await serializeXlsxWorkbook(state), chart = await xml(result.bytes);
  expect(result.warnings).toEqual([{code: "charts", sheetName: "Sheet1", message: "An unresolved chart source line was not exported."}]);
  const series = [...chart.matchAll(/<c:ser>([\s\S]*?)<\/c:ser>/g)];
  expect(series).toHaveLength(1);
  expect(series[0][1]).toContain("<c:f>'Sheet1'!$C$2:$C$3</c:f>");
  expect(chart).not.toContain("Dormant");
});
