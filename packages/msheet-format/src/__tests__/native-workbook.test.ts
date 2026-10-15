import {gzipNativeTestFile, readNativeTestFile} from "./helpers/native-test-file";
import {decodeNativeDocumentV5, encodeNativeDocumentV5} from "../native-document-v5";
import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {DEFAULT_WORKSHEET_PRINT_SETTINGS} from "@msheet/core/print-settings";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {RuntimeMsheetFormatAdapter, NativeWorkbookFormatError, RUNTIME_NATIVE_WORKBOOK_VERSION} from "../index";
import {createRichWorkbook} from "./rich-workbook.fixture";

type Runtime = ReturnType<typeof createWorkbookRuntime>;
const adapter = new RuntimeMsheetFormatAdapter({});
async function commit(runtime: Runtime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});
}
async function roundTrip(runtime: Runtime) {
  const source = runtime.snapshot().document(), exported = await adapter.export(source);
  const envelope = JSON.parse(await readNativeTestFile(exported.bytes));
  expect(envelope.format).toBe("msheet"); expect(envelope.version).toBe(RUNTIME_NATIVE_WORKBOOK_VERSION);
  const imported = await adapter.import(exported.bytes);
  expect(exported.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
  expect(imported.document).toEqual(source);
  const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect(JSON.parse(await readNativeTestFile((await adapter.export(loaded.runtime.snapshot().document())).bytes))).toEqual(JSON.parse(await readNativeTestFile(exported.bytes)));
    for (const object of Object.values(source.sheetObjects)) if (object.kind === "chart") {
      expect(loaded.runtime.snapshot().chartData(object.id)).toEqual(runtime.snapshot().chartData(object.id));
    }
  } finally {loaded.runtime.dispose();}
  expect(runtime.snapshot().document()).toEqual(source);
  return imported.document;
}
it("preserves the everyday example's formulas, validation and printing in current native bytes", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, error => {throw error;}), sheetId = "sheet-1";
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [["Region", "Amount"], ["North", "1250"], ["South", "=B2*2"]]
      .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 1, col: 0}, end: {row: 2, col: 0}}],
      allowBlank: true, invalidBehavior: "reject", condition: {kind: "list", source: {kind: "literal", values: ["North", "South"]}}}});
    await commit(runtime, {kind: "sheet.setPrintSettings", sheetId, settings: {...DEFAULT_WORKSHEET_PRINT_SETTINGS,
      orientation: "landscape", paperSize: {kind: "preset", id: "a4"},
      printArea: [{start: {row: 0, col: 0}, end: {row: 2, col: 1}}], printGridlines: true}});
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 1})).toMatchObject({input: "=B2*2", value: {kind: "number", value: 2500}});
    await roundTrip(runtime);
  } finally {runtime.dispose();}
});
it("round-trips durable embedded image objects", async () => {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  try {
    await commit(runtime, {kind: "image.create", definition: {sheetId: "sheet-1", name: "Logo", zIndex: 1,
      anchor: {cell: {row: 1, col: 2}, offsetX: 3, offsetY: 4, width: 120, height: 80},
      image: {contentType: "image/png", data: "iVBORw0KGgo=", description: "Company logo", title: "Corporate identity"}}});
    await roundTrip(runtime);
  } finally {runtime.dispose();}
});
it("round-trips Bubble source and explicit role references without loss", async () => {
  const runtime = createWorkbookRuntime({}, error => {throw error;}), sheetId = "sheet-1";
  const role = (col: number) => ({sheetId, range: {start: {row: 1, col}, end: {row: 3, col}}});
  try {
    await commit(runtime, {kind: "chart.create", definition: {sheetId, name: "Bubble chart", zIndex: 1,
      anchor: {cell: {row: 1, col: 4}, offsetX: 0, offsetY: 0, width: 420, height: 260},
      chart: {type: "bubble", source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, orientation: "columns"},
        series: [{sourceIndex: 0, valuesSource: role(1), xValuesSource: role(0), bubbleSizeSource: role(2)}]}}});
    await roundTrip(runtime);
  } finally {runtime.dispose();}
});
it("round-trips icon-set thresholds, reversal and hidden values without loss", async () => {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  try {
    await commit(runtime, {kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 9, col: 0}}],
      condition: {type: "iconSet", iconSet: "3TrafficLights1", thresholds: [{type: "percent", value: 33},
        {type: "formula", value: {kind: "formula", formula: "=PERCENTILE(A1:A10,0.67)"}, inclusive: false}],
        reverse: true, showValue: false}, format: {}}});
    await roundTrip(runtime);
  } finally {runtime.dispose();}
});
it("round-trips the complete rich workbook through a versioned envelope", async () => {
  const runtime = await createRichWorkbook();
  try {
    const document = await roundTrip(runtime), sheet = document.sheets[document.sheetOrder[0]];
    expect(Object.values(document.namedRanges).map(name => name.name)).toContain("SalesData");
    for (const owner of [document.tables, document.pivotSources, document.pivotTables, document.sheetObjects]) expect(Object.keys(owner)).toHaveLength(1);
    expect(sheet.conditionalFormats).toHaveLength(1);
    expect(sheet.printSettings).toMatchObject({orientation: "landscape", printGridlines: true, scaling: {kind: "fit-width"},
      printArea: [{start: {row: 0, col: 0}, end: {row: 8, col: 3}}], manualRowBreaks: [4, 8], manualColumnBreaks: [2],
      repeatRows: {start: 0, end: 1}, repeatColumns: {start: 0, end: 0},
      headerFooter: {header: {left: {kind: "sheet-name"}, right: {kind: "date"}}, footer: {center: {kind: "page-number"}}}});
    expect(document.settings).toMatchObject({currencySymbol: "€", locale: "fr-FR"});
    expect(document.customColors).toEqual(["#123456"]);
  } finally {runtime.dispose();}
});
it("keeps caller mutations isolated from the source workbook", async () => {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  try {
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Original"}]});
    const bytes = (await adapter.export(runtime.snapshot().document())).bytes;
    const caller = JSON.parse(JSON.stringify({document: decodeNativeDocumentV5(JSON.parse(await readNativeTestFile(bytes)).document)}));
    caller.document.authored.sheets["sheet-1"].cells.pages[0][4][0].content.input = "Changed outside";
    caller.document.authored.sheetOrder.push("not-a-sheet");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.input).toBe("Original");
    expect(runtime.snapshot().document().sheetOrder).toEqual(["sheet-1"]);
    expect((await adapter.import(bytes)).document).toEqual(runtime.snapshot().document());
  } finally {runtime.dispose();}
});
it.each([
  ["invalid-json", "{"],
  ["invalid-envelope", JSON.stringify({version: 5, document: {}})],
  ["unsupported-version", JSON.stringify({format: "msheet", version: 99, document: {}})],
  ["invalid-document", JSON.stringify({format: "msheet", version: 5, document: {}})],
])("rejects %s files with a typed error", async (code, text) => {
  await expect(adapter.import(await gzipNativeTestFile(text))).rejects.toBeInstanceOf(NativeWorkbookFormatError);
  await expect(adapter.import(await gzipNativeTestFile(text))).rejects.toMatchObject({code});
});
it("round-trips canonical gridline visibility, tab colors and visible sheets", async () => {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  try {
    await commit(runtime, {kind: "sheet.create", name: "Other"});
    await commit(runtime, {kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false});
    await commit(runtime, {kind: "sheet.setTabColor", sheetId: "sheet-1", color: "#AbC"});
    const document = await roundTrip(runtime);
    expect(document.sheets["sheet-1"]).toMatchObject({showGridlines: false, tabColor: "#aabbcc", visibility: "visible"});
    expect(document.sheets["sheet-2"]).toMatchObject({showGridlines: true, visibility: "visible"});
  } finally {runtime.dispose();}
});
it.each(["sheet-order", "visibility", "all-hidden", "gridlines", "tab-color", "crossing-outlines", "collapsed-flag", "permission", "cell-protection", "orphan-comment"] as const)(
  "rejects malformed current %s metadata on import and export without changing the source", async scenario => {
    const runtime = createWorkbookRuntime({rows: 20, cols: 10}, error => {throw error;});
    try {
      await commit(runtime, {kind: "sheet.create", name: "Other"});
      await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Target"}]});
      await commit(runtime, {kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {locked: false, hiddenFormula: true}}]});
      await commit(runtime, {kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true}}});
      const source = runtime.snapshot().document(), malformed = JSON.parse(JSON.stringify(source)), sheet = malformed.sheets["sheet-1"];
      switch (scenario) {
        case "sheet-order": malformed.sheetOrder.push("missing-sheet"); break;
        case "visibility": sheet.visibility = "very-hidden"; break;
        case "all-hidden": sheet.visibility = "hidden"; malformed.sheets["sheet-2"].visibility = "hidden"; break;
        case "gridlines": sheet.showGridlines = "no"; break;
        case "tab-color": sheet.tabColor = "cornflowerblue"; break;
        case "crossing-outlines": sheet.rowGroups = [{id: "row-1", start: 1, end: 4, collapsed: false}, {id: "row-2", start: 3, end: 6, collapsed: false}]; break;
        case "collapsed-flag": sheet.rowGroups = [{id: "row-1", start: 1, end: 3, collapsed: "yes"}]; break;
        case "permission": sheet.protection.permissions.formatCells = "yes"; break;
        case "cell-protection": sheet.cells[0].data.format.locked = "yes"; break;
        case "orphan-comment": sheet.cells[0].data.commentThread = {
          persons: [{id: "11111111-1111-4111-8111-111111111111", displayName: "Ada"}],
          comments: [{id: "bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb", parentId: "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa",
            personId: "11111111-1111-4111-8111-111111111111", createdAt: "2026-08-19T10:00:00.000Z", text: "Orphan reply"}]}; break;
      }
      const before = JSON.stringify(malformed);
      await expect(adapter.export(malformed)).rejects.toMatchObject({code: "invalid-document"});
      await expect(adapter.import(await gzipNativeTestFile(JSON.stringify({format: "msheet", version: 5, document: encodeNativeDocumentV5(malformed)}))))
        .rejects.toMatchObject({code: "invalid-document"});
      expect(JSON.stringify(malformed)).toBe(before); expect(runtime.snapshot().document()).toEqual(source);
    } finally {runtime.dispose();}
  });
