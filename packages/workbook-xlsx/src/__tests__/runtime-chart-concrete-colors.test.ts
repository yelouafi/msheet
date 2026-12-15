import {expect, it} from "vitest";
import {createWorkbookRuntime, type WorkbookCommand, type ChartDefinition} from "@msheet/workbook-runtime";
import {OFFICE_COLOR_THEME} from "@msheet/core/colors";
import {readOoxmlArchive} from "@msheet/ooxml";
import {readXlsx} from "@msheet/xlsx";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

type Chart = NonNullable<ChartDefinition["chart"]>;
const adapter = new RuntimeWorkbookXlsxAdapter({}), sheetId = "sheet-1";
const themeWarning = "Chart text, axis, gridline and background defaults follow the workbook theme in Excel and may differ from msheet.";
const paletteWarning = "Current chart colors are exported as concrete RGB; custom chart palettes for future series and categories are not preserved.";
const transparencyWarning = "Chart transparency without an explicit component color is not represented by the supported XLSX chart model and was omitted during export.";
const range = (col: number) => ({sheetId, range: {start: {row: 1, col}, end: {row: 7, col}}});
const categoryLine = (row: number) => ({sheetId, range: {start: {row, col: 0}, end: {row, col: 1}}});
const source = (series = 2) => ({kind: "range" as const, sheetId, orientation: "columns" as const, range: {start: {row: 0, col: 0}, end: {row: 7, col: series}}});
async function commit(runtime: ReturnType<typeof createWorkbookRuntime>, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});
}
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 20, cols: 20}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [
    ["Category", "One", "Two", "Three", "Four", "Five", "Six", "Seven"],
    ...Array.from({length: 7}, (_, row) => Array.from({length: 8}, (_, col) => String(row + col + 1))),
  ].flatMap((values, row) => values.map((input, col) => ({row, col, input})))});
  const before = runtime.snapshot();
  await commit(runtime, {kind: "workbook.setColorTheme", expectedColorTheme: before.colorTheme, colorTheme: {colors: {...before.colorTheme.colors, accent1: "#ff00ff"}}});
  return runtime;
}
async function chart(runtime: ReturnType<typeof createWorkbookRuntime>, spec: Chart, name = "Colors", zIndex = 0) {
  await commit(runtime, {kind: "chart.create", definition: {sheetId, name, zIndex, anchor: {cell: {row: 10, col: 1}, offsetX: 0, offsetY: 0, width: 420, height: 260}, chart: spec}});
}
async function chartXml(bytes: Uint8Array) {
  const {parts} = await readOoxmlArchive(bytes);
  const charts = [...parts].filter(([path]) => /^xl\/charts\/chart\d+\.xml$/.test(path)).sort(([a], [b]) => a.localeCompare(b));
  return charts.map(([, value]) => new TextDecoder().decode(value));
}
const seriesXml = (xml: string) => [...xml.matchAll(/<c:ser>([\s\S]*?)<\/c:ser>/g)].map(match => match[1]);
const rgb = (xml: string) => [...xml.matchAll(/<a:srgbClr val="([0-9A-F]+)"/g)].map(match => match[1]);

it("exports default columns and RGB controls concretely, wraps the seventh series and leaves authoring unchanged", async () => {
  const runtime = await fixture();
  try {
    await chart(runtime, {type: "column", source: source(7)});
    await chart(runtime, {type: "column", source: source(1), series: [{sourceLine: range(1), color: "#4285f4"}]}, "RGB control", 1);
    const before = runtime.snapshot(), document = before.document(), original = JSON.stringify(document);
    const exported = await adapter.export(document), xml = await chartXml(exported.bytes);
    expect(exported.diagnostics).toEqual([]);
    expect(xml).toHaveLength(2);
    expect(seriesXml(xml[0]).map(rgb)).toEqual([["4285F4"], ["34A853"], ["FBBC04"], ["EA4335"], ["7E57C2"], ["00ACC1"], ["4285F4"]]);
    expect(seriesXml(xml[1]).map(rgb)).toEqual([["4285F4"]]);
    expect(xml.join("")).not.toContain("schemeClr");
    const reopened = await adapter.import(exported.bytes), charts = Object.values(reopened.document.sheetObjects);
    expect(charts).toHaveLength(2);
    expect(charts[0].chart?.series?.map(item => item.style?.fill?.color)).toEqual(["#4285f4", "#34a853", "#fbbc04", "#ea4335", "#7e57c2", "#00acc1", "#4285f4"]);
    expect(charts[1].chart?.series?.[0].style?.fill?.color).toBe("#4285f4");
    expect(runtime.snapshot()).toBe(before);
    expect(JSON.stringify(document)).toBe(original);
  } finally {runtime.dispose();}
});

it.each(["line", "scatter", "bubble"] as const)("materializes %s component colors and keeps authored components and white marker outlines", async type => {
  const runtime = await fixture();
  try {
    const roles = type === "line" ? {} : {xValuesSource: range(0), ...(type === "bubble" ? {bubbleSizeSource: range(3)} : {})};
    await chart(runtime, {type, series: [
      {valuesSource: range(1), ...roles, style: {fill: {transparency: 0.25}, line: {transparency: 0.4}}},
      {valuesSource: range(2), ...roles, color: "#102030", style: {fill: {color: "#123456"}, line: {color: "#654321"}, marker: {fill: {color: "#abcdef"}, line: {color: "#fedcba"}}}},
    ]});
    const exported = await adapter.export(runtime.snapshot().document()), xml = await chartXml(exported.bytes);
    expect(exported.diagnostics).toEqual([]);
    expect(xml).toHaveLength(1);
    const items = seriesXml(xml[0]);
    expect(items).toHaveLength(2);
    expect(rgb(items[0])).toEqual(type === "bubble" ? ["4285F4", "4285F4"] : ["4285F4", "4285F4", "4285F4", "FFFFFF"]);
    expect(rgb(items[1])).toEqual(type === "bubble" ? ["123456", "654321"] : ["123456", "654321", "ABCDEF", "FEDCBA"]);
    expect(items[0]).toContain('<a:alpha val="75000"/>');
    expect(items[0]).toContain('<a:alpha val="60000"/>');
    expect(xml[0]).not.toContain("schemeClr");
  } finally {runtime.dispose();}
});

it.each(["pie", "doughnut"] as const)("exports every %s category with concrete cycling colors and preserves authored overrides", async type => {
  const runtime = await fixture();
  try {
    await chart(runtime, {type, source: source(type === "doughnut" ? 2 : 1), categoryStyles: [{sourceLine: categoryLine(2), color: "#abcdef"}, {sourceLine: categoryLine(3), fill: {color: "#123456"}, line: {color: "#654321", width: 2}}]});
    const exported = await adapter.export(runtime.snapshot().document()), xml = await chartXml(exported.bytes);
    expect(exported.diagnostics).toEqual([]);
    expect(xml).toHaveLength(1);
    const points = [...xml[0].matchAll(/<c:dPt>([\s\S]*?)<\/c:dPt>/g)].map(match => match[1]);
    const expected = [["4285F4"], ["ABCDEF"], ["123456", "654321"], ["EA4335"], ["7E57C2"], ["00ACC1"], ["4285F4"]];
    expect(points).toHaveLength(type === "doughnut" ? 14 : 7);
    expect(points.map(rgb)).toEqual(type === "doughnut" ? [...expected, ...expected] : expected);
    expect(xml[0]).not.toContain("schemeClr");
    const reopened = await adapter.import(exported.bytes), charts = Object.values(reopened.document.sheetObjects);
    expect(charts).toHaveLength(1);
    expect(charts[0].chart?.categoryStyles?.map(item => item.fill?.color)).toEqual(["#4285f4", "#abcdef", "#123456", "#ea4335", "#7e57c2", "#00acc1", "#4285f4"]);
  } finally {runtime.dispose();}
});

it("uses presentation indexes for reordered and hidden source series and colors combo secondary axes", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, {kind: "sheet.setAxisRangeVisibility", sheetId, axis: "column", ranges: [{start: 1, end: 1}], hidden: true});
    await chart(runtime, {type: "column", source: source(7), dataOptions: {includeHiddenColumns: false},
      series: [{sourceLine: range(7)}, {sourceLine: range(1)}, {sourceLine: range(3)}], seriesStyles: [{fill: {color: "#112233"}}, {}, {line: {color: "#778899"}}]});
    await chart(runtime, {type: "column", source: source(), series: [{sourceLine: range(1)}, {sourceLine: range(2), chartType: "line", axisGroup: "secondary"}]}, "Combo", 1);
    const exported = await adapter.export(runtime.snapshot().document()), xml = await chartXml(exported.bytes);
    expect(xml).toHaveLength(2);
    expect(seriesXml(xml[0]).map(rgb)).toEqual([["112233"], ["34A853"], ["778899", "778899"]]);
    expect(seriesXml(xml[1]).map(rgb)).toEqual([["4285F4"], ["34A853", "34A853", "FFFFFF"]]);
    expect(xml[1]).toContain("<c:lineChart>");
    expect(xml.join("")).not.toContain("schemeClr");
  } finally {runtime.dispose();}
});

it("materializes default PivotChart series colors", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, {kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 10},
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 7, col: 2}}, fieldIds: ["category", "one", "two"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["category"], columnFieldIds: [], filters: [], measures: [{id: "one-sum", caption: "One", sourceFieldId: "one", summarizeBy: "sum"}, {id: "two-sum", caption: "Two", sourceFieldId: "two", summarizeBy: "sum"}]}});
    const pivotIds = Object.keys(runtime.snapshot().document().pivotTables);
    expect(pivotIds).toHaveLength(1);
    await chart(runtime, {type: "column", pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: pivotIds[0], orientation: "columns"}, series: [{sourceIndex: 0}, {sourceIndex: 1}]});
    const exported = await adapter.export(runtime.snapshot().document()), xml = await chartXml(exported.bytes);
    expect(xml).toHaveLength(1);
    expect(seriesXml(xml[0]).map(rgb)).toEqual([["4285F4"], ["34A853"]]);
    expect(xml[0]).toContain("<c:pivotSource>");
    expect(xml[0]).not.toContain("schemeClr");
  } finally {runtime.dispose();}
});

it("exports custom chart palette colors while retaining future-series loss and genuine unsupported transparency warnings", async () => {
  const runtime = await fixture();
  try {
    await chart(runtime, {type: "column", source: source(), style: {palette: ["#112233", "#445566"]}});
    await chart(runtime, {type: "bubble", series: [{valuesSource: range(1), xValuesSource: range(0), bubbleSizeSource: range(3), style: {marker: {fill: {transparency: 0.25}}}}]}, "Unsupported marker", 1);
    const exported = await adapter.export(runtime.snapshot().document()), xml = await chartXml(exported.bytes);
    expect(xml).toHaveLength(2);
    expect(seriesXml(xml[0]).map(rgb)).toEqual([["112233"], ["445566"]]);
    expect(exported.diagnostics).toEqual([{severity: "warning", code: "charts", sheetName: "Sheet1", message: paletteWarning}, {severity: "warning", code: "charts", sheetName: "Sheet1", message: transparencyWarning}]);
    const reopened = await adapter.import(exported.bytes), charts = Object.values(reopened.document.sheetObjects);
    expect(charts).toHaveLength(2);
    expect(charts[0].chart?.style?.palette).toBeUndefined();
  } finally {runtime.dispose();}
});

it("materializes custom circular palette colors for every current category without overwriting its authored override", async () => {
  const runtime = await fixture();
  try {
    await chart(runtime, {type: "doughnut", source: source(1), style: {palette: ["#112233", "#445566"]}, categoryStyles: [{sourceLine: categoryLine(2), color: "#abcdef"}]});
    const exported = await adapter.export(runtime.snapshot().document()), xml = await chartXml(exported.bytes);
    expect(xml).toHaveLength(1);
    const points = [...xml[0].matchAll(/<c:dPt>([\s\S]*?)<\/c:dPt>/g)].map(match => match[1]);
    expect(points.map(rgb)).toEqual([["112233"], ["ABCDEF"], ["112233"], ["445566"], ["112233"], ["445566"], ["112233"]]);
    expect(exported.diagnostics).toEqual([{severity: "warning", code: "charts", sheetName: "Sheet1", message: paletteWarning}]);
    expect(xml[0]).not.toContain("schemeClr");
  } finally {runtime.dispose();}
});

it.each([undefined, "accent1", "dk1", "lt1"] as const)("bounds implicit chart-default diagnostics by sheet for palette change %s", async slot => {
  const runtime = await fixture();
  try {
    await chart(runtime, {type: "column", source: source()});
    await chart(runtime, {type: "line", source: source()}, "Second chart", 1);
    const document = runtime.snapshot().document(), colorTheme = slot ? {colors: {...OFFICE_COLOR_THEME.colors, [slot]: "#abcdef"}} : undefined;
    const exported = await adapter.export({...document, colorTheme});
    expect((await readXlsx(exported.bytes)).workbook.sheets[0].charts).toHaveLength(2);
    expect(exported.diagnostics).toEqual(slot === "dk1" || slot === "lt1" ? [{severity: "warning", code: "charts", sheetName: "Sheet1", message: themeWarning}] : []);
  } finally {runtime.dispose();}
});

it("reports implicit theme defaults once on each chart sheet and omits the warning for fully authored visible defaults", async () => {
  const runtime = await fixture();
  try {
    await chart(runtime, {type: "column", source: source()});
    await chart(runtime, {type: "column", source: source()}, "Another", 1);
    await commit(runtime, {kind: "sheet.create", name: "Other"});
    await commit(runtime, {kind: "chart.create", definition: {sheetId: "sheet-2", name: "Other chart", zIndex: 0,
      anchor: {cell: {row: 0, col: 0}, offsetX: 0, offsetY: 0, width: 420, height: 260}, chart: {type: "column", source: source()}}});
    const document = runtime.snapshot().document(), colorTheme = {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#abcdef", lt1: "#fedcba"}};
    const exported = await adapter.export({...document, colorTheme});
    expect(await chartXml(exported.bytes)).toHaveLength(3);
    expect(exported.diagnostics).toEqual([
      {severity: "warning", code: "charts", sheetName: "Sheet1", message: themeWarning},
      {severity: "warning", code: "charts", sheetName: "Other", message: themeWarning},
    ]);
  } finally {runtime.dispose();}
  const explicit = await fixture();
  try {
    await chart(explicit, {type: "column", source: source(), showTitle: false, showLegend: false, showCategoryAxis: false, showValueAxis: false, showGridlines: false,
      style: {chartArea: {fill: {color: "#ffffff"}}, plotArea: {fill: {color: "#ffffff"}}}});
    await chart(explicit, {type: "pie", source: source(1), showTitle: false, showLegend: false,
      style: {chartArea: {fill: {color: "#ffffff"}}, plotArea: {fill: {color: "#ffffff"}}}}, "No circular axes", 1);
    const document = explicit.snapshot().document();
    const exported = await adapter.export({...document, colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#abcdef"}}});
    expect(await chartXml(exported.bytes)).toHaveLength(2);
    expect(exported.diagnostics).toEqual([]);
  } finally {explicit.dispose();}
});
