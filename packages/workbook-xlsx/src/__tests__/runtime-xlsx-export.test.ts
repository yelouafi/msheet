import {expect, it} from "vitest";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {readXlsx} from "@msheet/xlsx";
import {RuntimeWorkbookXlsxAdapter, serializeRuntimeXlsxWorkbook} from "@msheet/workbook-xlsx/runtime";
const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
it.each(["workbook", "worksheet"] as const)("exports the exact %s hyperlink target with an explicit binding-loss warning", async kind => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {}), sheetId = "sheet-1";
  await runtime.execute({kind: "name.setRange", name: "Place", sheetId, start: {row: 1, col: 2}});
  await runtime.execute({kind: "name.setRange", name: "Place", sheetId, start: {row: 3, col: 4}, scope: {kind: "worksheet", sheetId}});
  const scope = kind === "workbook" ? {kind} : {kind, sheetId};
  expect((await runtime.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0,
    hyperlink: {kind: "namedRange", name: "Place", scope, tooltip: "Go", display: "Place"}}]})).status).toBe("committed");
  const before = runtime.snapshot().document(), adapter = new RuntimeWorkbookXlsxAdapter({});
  const exported = await adapter.export(before);
  expect(exported.diagnostics).toContainEqual(expect.objectContaining({code: "hyperlinks", message: expect.stringContaining("defined-name binding was not preserved")}));
  const imported = await adapter.import(exported.bytes);
  const link = imported.document.sheets["sheet-1"].cells.find(cell => cell.row === 0 && cell.col === 0)?.data.hyperlink;
  expect(link).toMatchObject({kind: "range", sheetId: "sheet-1", range: {start: kind === "workbook" ? {row: 1, col: 2} : {row: 3, col: 4}}, tooltip: "Go", display: "Place"});
  expect(runtime.snapshot().document()).toEqual(before);
});
it("exports an explicitly scoped named chart from its actual target and reports the binding loss", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {}), sheetId = "sheet-1";
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Value"}, {row: 1, col: 0, input: "4"},
    {row: 0, col: 2, input: "Local"}, {row: 1, col: 2, input: "9"}]});
  await runtime.execute({kind: "name.setRange", name: "Data", sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 0}});
  await runtime.execute({kind: "name.setRange", name: "Data", sheetId, start: {row: 0, col: 2}, end: {row: 1, col: 2}, scope: {kind: "worksheet", sheetId}});
  expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Scoped", zIndex: 0,
    anchor: {cell: {row: 3, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    chart: {type: "column", source: {kind: "namedRange", name: "Data", scope: {kind: "workbook"}, orientation: "columns"}}}})).status).toBe("committed");
  const before = runtime.snapshot().document(), adapter = new RuntimeWorkbookXlsxAdapter({});
  const encoded = await serializeRuntimeXlsxWorkbook(before);
  expect(encoded.warnings).toContainEqual(expect.objectContaining({code: "charts", message: expect.stringContaining("defined-name binding was not preserved")}));
  const imported = await adapter.import(encoded.bytes);
  const {loadWorkbookRuntime} = await import("@msheet/workbook-runtime");
  const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const chart = Object.values(imported.document.sheetObjects).find(object => object.kind === "chart")!;
  expect(loaded.runtime.snapshot().chartData(chart.id)!.series[0].points[0].y.numericValue).toBe(4);
  expect(runtime.snapshot().document()).toEqual(before);
});
it("exports cached formulas, dynamic arrays and errors from a validated snapshot", async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "10"}, {row: 1, col: 0, input: "=SUM(A1,2)"}, {row: 2, col: 0, input: "=1/0"},
    {row: 0, col: 3, input: "=SEQUENCE(2,2)"},
  ]})).status).toBe("committed");
  const document = runtime.snapshot().document(), before = JSON.stringify(document);
  const adapter = new RuntimeWorkbookXlsxAdapter(options), exported = await adapter.export(document);
  const decoded = await readXlsx(exported.bytes), cells = decoded.workbook.sheets[0].cells;
  expect(cells.find(cell => cell.row === 1 && cell.col === 0)).toMatchObject({value: {kind: "number", value: 12}, formula: {kind: "dynamic-array", expression: "SUM(A1,2)", reference: "A2"}});
  expect(cells.find(cell => cell.row === 2 && cell.col === 0)?.value).toMatchObject({kind: "error", value: "#DIV/0!"});
  expect(cells.find(cell => cell.row === 0 && cell.col === 3)?.formula).toMatchObject({kind: "dynamic-array"});
  expect(cells.find(cell => cell.row === 1 && cell.col === 4)?.value).toEqual({kind: "number", value: 4});
  const reimported = await adapter.import(exported.bytes);
  expect(reimported.document.results.cells["sheet-1"].find(cell => cell.row === 1 && cell.col === 0)?.data.value).toEqual({kind: "number", value: 12});
  expect(JSON.stringify(document)).toBe(before);
  const invalid = JSON.parse(before); invalid.results.cells["sheet-1"].find((cell: {row: number; col: number}) => cell.row === 1 && cell.col === 0).data.value.value = 999;
  await expect(adapter.export(invalid)).rejects.toThrow();
});
it("exports a manual Pivot's retained values and authored formatting over newer source cells", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 12, ...options}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "10"}]});
  expect((await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 1, col: 6, format: {bold: true}}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 5},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", caption: "Total", sourceFieldId: "amount", summarizeBy: "sum"}]}})).status).toBe("committed");
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "99"}]});
  const document = runtime.snapshot().document(), exported = await readXlsx((await serializeRuntimeXlsxWorkbook(document, options)).bytes);
  const cells = exported.workbook.sheets[0].cells;
  expect(cells.find(cell => cell.row === 1 && cell.col === 0)?.value).toEqual({kind: "number", value: 99});
  const total = cells.find(cell => cell.row === 1 && cell.col === 6)!;
  expect(total.value).toEqual({kind: "number", value: 10});
  expect(exported.workbook.styles[total.styleIndex!]).toMatchObject({font: {bold: true}});
  expect(exported.workbook.pivotCaches?.[0].refreshOnLoad).toBe(false);
});

it("preserves disjoint hyperlink membership through an XLSX defined name", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, ...options}, () => {});
  expect((await runtime.execute({kind: "cells.annotate", sheetId: "sheet-1", writes: [{row: 0, col: 0,
    hyperlink: {kind: "range", sheetId: "sheet-1", areas: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}, {start: {row: 3, col: 1}, end: {row: 3, col: 1}}]}}]})).status).toBe("committed");
  const exported = await readXlsx((await serializeRuntimeXlsxWorkbook(runtime.snapshot().document(), options)).bytes);
  const name = exported.workbook.definedNames?.find(name => name.name.startsWith("_msheet_link_"))!;
  expect(exported.workbook.definedNames).toHaveLength(1);
  expect(exported.workbook.sheets[0].hyperlinks).toHaveLength(1);
  expect(name.expression).toBe("Sheet1!$B$2,Sheet1!$B$4");
  expect(exported.workbook.sheets[0].hyperlinks?.[0].location).toBe(name.name);
});
it("reports extra worksheet filters while retaining their current hidden rows", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, ...options}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "A"}, {row: 1, col: 0, input: "drop"}, {row: 2, col: 0, input: "keep"},
    {row: 0, col: 3, input: "B"}, {row: 1, col: 3, input: "drop"}, {row: 2, col: 3, input: "keep"},
  ]});
  for (const [filterId, col] of [["first", 0], ["second", 3]] as const)
    expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1", filterId},
      range: {start: {row: 0, col}, end: {row: 2, col}}, hasHeaders: true, criteria: {[col]: {type: "equals", value: "keep"}}})).status).toBe("committed");
  const exported = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document(), options), decoded = await readXlsx(exported.bytes);
  expect(exported.warnings).toContainEqual(expect.objectContaining({code: "tables-and-filters", message: expect.stringContaining("Only the first")}));
  expect(decoded.workbook.sheets[0].autoFilter?.range).toEqual({start: {row: 0, col: 0}, end: {row: 2, col: 0}});
  expect(decoded.workbook.sheets[0].rows.find(row => row.index === 1)?.hidden).toBe(true);
});

it("exports an authored table-total override as the displayed total", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, ...options}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Item"}, {row: 0, col: 1, input: "Amount"}, {row: 1, col: 0, input: "A"}, {row: 1, col: 1, input: "10"}]});
  expect((await runtime.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 1, col: 1}, name: "Orders", hasHeaders: true})).status).toBe("committed");
  const table = Object.values(runtime.snapshot().tables)[0];
  await runtime.execute({kind: "table.setColumnTotal", tableId: table.id, columnId: table.columns[1].id, total: {kind: "aggregate", function: "sum"}});
  await runtime.execute({kind: "table.setTotalsVisible", tableId: table.id, visible: true});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 1, input: "19"}]})).status).toBe("committed");
  const adapter = new RuntimeWorkbookXlsxAdapter(options), exported = await adapter.export(runtime.snapshot().document());
  const decoded = await readXlsx(exported.bytes);
  expect(decoded.workbook.sheets[0].cells.find(cell => cell.row === 2 && cell.col === 1)?.value).toEqual({kind: "number", value: 19});
  expect(decoded.workbook.sheets[0].tables?.[0].columns[1].totalFunction).toBe("none");
  const imported = await adapter.import(exported.bytes);
  expect(imported.document.sheets["sheet-1"].cells.find(cell => cell.row === 2 && cell.col === 1)?.data.content).toMatchObject({kind: "literal", value: {kind: "number", value: 19}});
});
it("exports retained Bubble layout as explicit Pie references without shifting its first sample", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {}), sheetId = "sheet-1";
  await runtime.execute({kind: "cells.write", sheetId, writes: [["1", "10", "100"], ["2", "20", "200"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Pie", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {type: "pie", source: {kind: "range", sheetId, orientation: "columns", layout: "bubble", range: {start: {row: 0, col: 0}, end: {row: 1, col: 2}}},
      series: [{sourceIndex: 1}, {sourceIndex: 0}, {sourceIndex: 2}]}}});
  const before = runtime.snapshot().document(), exported = await serializeRuntimeXlsxWorkbook(before);
  expect(exported.warnings.some(warning => warning.code === "charts" && warning.message.includes("not exported"))).toBe(false);
  const read = await readXlsx(exported.bytes);
  expect(read.workbook.sheets[0].charts).toHaveLength(1);
  const adapter = new RuntimeWorkbookXlsxAdapter({}), imported = await adapter.import(exported.bytes);
  const chart = Object.values(imported.document.sheetObjects).find(object => object.kind === "chart")!;
  expect(chart).toBeTruthy();
  const {loadWorkbookRuntime} = await import("@msheet/workbook-runtime");
  const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  expect(loaded.runtime.snapshot().chartData(chart.id)!.series[0].points.map(point => point.y.numericValue)).toEqual([10, 20]);
  expect(loaded.runtime.snapshot().chartData(chart.id)!.categories.map(category => category.text)).toEqual(["1", "2"]);
  expect(runtime.snapshot().document()).toEqual(before);
});


it("round trips an explicit current-workbook name past a local shadow", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), sheetId = "sheet-1";
  for (const [scope, input] of [[{kind: "workbook"}, "=2"], [{kind: "worksheet", sheetId}, "=7"]] as const)
    expect((await runtime.execute({kind: "name.setFormula", name: "Tax", sheetId, scope,
      baseCell: {row: 0, col: 0}, refersTo: input})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId,
    writes: [{row: 0, col: 0, input: "=[0]!Tax+Tax"}]})).status).toBe("committed");
  const adapter = new RuntimeWorkbookXlsxAdapter({});
  const exported = await adapter.export(runtime.snapshot().document());
  const decoded = await readXlsx(exported.bytes);
  expect(decoded.workbook.sheets[0].cells[0]).toMatchObject({
    formula: {expression: "[0]!Tax+Tax"}, value: {kind: "number", value: 9}});
  const imported = await adapter.import(exported.bytes);
  const {loadWorkbookRuntime} = await import("@msheet/workbook-runtime");
  const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toMatchObject({
    input: "=[0]!Tax+Tax", value: {kind: "number", value: 9}});
});

it("warns when XLSX preserves measured height but loses the automatic minimum", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), adapter = new RuntimeWorkbookXlsxAdapter({});
  runtime.attachRowHeightResolver(() => ({updates: [{sheetId: "sheet-1", writes: [{index: 0, size: 72}]}],
    automaticRows: [{sheetId: "sheet-1", row: 0, size: 72, baseSize: null}]}));
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "text"}]});
  const before = runtime.snapshot().document(), exported = await adapter.export(before);
  expect(exported.diagnostics).toContainEqual(expect.objectContaining({code: "dimensions-approximated", message: expect.stringContaining("original minimum height")}));
  const imported = await adapter.import(exported.bytes);
  expect(imported.document.sheets["sheet-1"].rowHeights[0]).toBe(72);
  expect(imported.document.results.automaticRows).toBeUndefined();
  expect(runtime.snapshot().document()).toEqual(before); runtime.dispose();
});

it.each([false, true])("omits a missing-sheet hyperlink without losing its cell with multipleAreas=%s", async multipleAreas => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Retained text"}]})).status).toBe("committed");
    const first = {start: {row: 1, col: 1}, end: {row: 1, col: 1}};
    const hyperlink = {kind: "range" as const, sheetId: "missing-sheet", tooltip: "Unavailable", display: "Jump",
      ...(multipleAreas ? {areas: [first, {start: {row: 3, col: 1}, end: {row: 3, col: 1}}]} : {range: first})};
    const note = {author: "Reader", text: "Keep this annotation"};
    expect((await runtime.execute({kind: "cells.annotate", sheetId: "sheet-1", writes: [{row: 0, col: 0, hyperlink, note}]})).status).toBe("committed");
    const before = runtime.snapshot(), document = before.document();
    const adapter = new RuntimeWorkbookXlsxAdapter({});
    const exported = await adapter.export(document);
    expect(exported.diagnostics).toEqual([{severity: "warning", code: "hyperlinks",
      message: "A hyperlink targeting a missing worksheet was not exported.", sheetName: "Sheet1"}]);
    const decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.sheets[0].hyperlinks ?? []).toEqual([]);
    expect(decoded.workbook.definedNames ?? []).toEqual([]);
    const imported = await adapter.import(exported.bytes);
    const cell = imported.document.sheets["sheet-1"].cells.find(cell => cell.row === 0 && cell.col === 0)!.data;
    expect(cell.content).toMatchObject({kind: "literal", input: "Retained text", value: "Retained text"});
    expect(cell.note).toEqual(note);
    expect(cell.hyperlink).toBeUndefined();
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document()).toEqual(document);
    expect(before.cell("sheet-1", {row: 0, col: 0})?.hyperlink).toEqual(hyperlink);
  } finally {runtime.dispose();}
});
