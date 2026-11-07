import {createOoxmlPackage, readOoxmlArchive, writeOoxmlArchive} from "@msheet/ooxml";
import {encodeXlsxCoreWorkbook, readXlsx, type XlsxCoreStyleRecord, type XlsxCoreWorksheetRecord} from "@msheet/xlsx";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookDocument} from "@msheet/workbook-runtime";
import {beforeEach, expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {axisImportWork} from "../xlsx-codec-axis-formats";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

// The builder's input size is the deterministic work contract: source spans
// must reach it without coordinate expansion, even if the result coalesces.
const work = vi.hoisted(() => ({sizes: [] as number[]}));
vi.mock("@msheet/core/axis-formats", async importOriginal => {
  const original = await importOriginal<typeof import("@msheet/core/axis-formats")>();
  const meter = (builder: typeof original.buildRowFormatRuns) => (segments: Parameters<typeof builder>[0]) => {
    work.sizes.push(segments.length);
    if (segments.length > 300) throw Error("Axis builder input exceeds source-record budget (300).");
    return builder(segments);
  };
  return {...original, buildRowFormatRuns: meter(original.buildRowFormatRuns), buildColumnFormatRuns: meter(original.buildColumnFormatRuns)};
});
beforeEach(() => {work.sizes.length = 0; axisImportWork.dimensionVisits = 0; axisImportWork.outlineVisits = 0;});
const adapter = new RuntimeWorkbookXlsxAdapter();
async function source(sheet: Partial<XlsxCoreWorksheetRecord>, styles: XlsxCoreStyleRecord[] = [{}, {fillColor: "#ffffff"}]) {
  return writeOoxmlArchive(encodeXlsxCoreWorkbook({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
    styles, sheets: [{name: "Axes", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      columns: [], rows: [], cells: [], merges: [], ...sheet}]}));
}
function document(): WorkbookDocument {
  const runtime = createWorkbookRuntime({}, () => {});
  try {return JSON.parse(JSON.stringify(runtime.snapshot().document()));} finally {runtime.dispose();}
}

it("imports A:XFD as exactly one run without growing the grid or authoring cells", async () => {
  const result = await adapter.import(await source({columns: [{min: 0, max: 16383, styleIndex: 1}]}));
  expect(result.document.sheetOrder).toEqual(["sheet-1"]);
  expect(result.document.sheets["sheet-1"]).toMatchObject({columnFormats: [{start: 0, end: 16383, format: {bgColor: "#ffffff"}}], gridCols: 26, cells: [], columnWidths: {}});
  expect(result.diagnostics).toEqual([]);
});
it.each(['indexed="9"', 'theme="0"'])("imports white axis fill from %s", async color => {
  const archive = await readOoxmlArchive(await source({columns: [{min: 0, max: 16383, styleIndex: 1}]}));
  const parts = new Map(archive.parts), xml = new TextDecoder().decode(parts.get("xl/styles.xml"));
  parts.set("xl/styles.xml", new TextEncoder().encode(xml.replace('rgb="FFFFFFFF"', color)));
  const result = await adapter.import(await writeOoxmlArchive(createOoxmlPackage(parts)));
  const loaded = loadWorkbookRuntime(result.document, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {expect(loaded.runtime.snapshot().format("sheet-1", {row: 0, col: 0}).format?.bgColor).toEqual({hex: "#ffffff"});}
  finally {loaded.runtime.dispose();}
  expect(result.document.sheets["sheet-1"].columnFormats).toHaveLength(1);
});
it("coalesces equal adjacent styles independently of widths", async () => {
  const result = await adapter.import(await source({columns: [{min: 0, max: 0, width: 10, styleIndex: 1}, {min: 1, max: 1, width: 20, styleIndex: 1}]}));
  expect(result.document.sheets["sheet-1"].columnFormats).toEqual([{start: 0, end: 1, format: {bgColor: "#ffffff"}}]);
  expect(result.document.sheets["sheet-1"].columnWidths).toEqual({0: 75, 1: 145});
  expect(result.diagnostics).toEqual([{severity: "warning", code: "dimensions-approximated", sheetName: "Axes", message: "Excel column widths and row heights are converted approximately."}]);
});
it("uses whole row replacement at empty intersections and retains Excel p2's materialised C5", async () => {
  const result = await adapter.import(await source({columns: [{min: 2, max: 2, styleIndex: 1}], rows: [{index: 4, styleIndex: 2}, {index: 5, styleIndex: 2}],
    cells: [{row: 4, col: 2, styleIndex: 1}]}, [{}, {fillColor: "#ffff00", font: {italic: true, color: "#000000"}}, {fillColor: "#0000ff"}]));
  const sheet = result.document.sheets["sheet-1"];
  expect(sheet.cells).toEqual([{row: 4, col: 2, data: {content: {kind: "literal", input: "", value: null}, format: {italic: true, textColor: "#000000", bgColor: "#ffff00"}}}]);
  expect(sheet.rowFormats).toEqual([{start: 4, end: 5, format: {bgColor: "#0000ff"}}]);
  const loaded = loadWorkbookRuntime(result.document, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect(loaded.runtime.snapshot().format("sheet-1", {row: 5, col: 2}).format).toEqual({bgColor: {hex: "#0000ff"}, textColor: {hex: "#000000"}});
    expect(loaded.runtime.snapshot().format("sheet-1", {row: 4, col: 2}).format?.bgColor).toEqual({hex: "#ffff00"});
  } finally {loaded.runtime.dispose();}
  expect(result.diagnostics).toEqual([]);
});
it("counts source axis records per dropped category while default cells mask axes", async () => {
  const result = await adapter.import(await source({columns: [{min: 0, max: 100, styleIndex: 1}, {min: 101, max: 16383, styleIndex: 1}], rows: [{index: 4, styleIndex: 1}],
    cells: [{row: 0, col: 0, value: {kind: "number", value: 1}}, {row: 4, col: 2, styleIndex: 0, value: {kind: "number", value: 2}}, {row: 4, col: 3, styleIndex: 1, value: {kind: "number", value: 3}}]},
    [{}, {fillColor: "#ffffff", border: {left: {style: "thin"}}, alignment: {horizontal: "centerContinuous", vertical: "top"}}]));
  expect(result.document.sheets["sheet-1"].columnFormats).toEqual([{start: 0, end: 16383, format: {bgColor: "#ffffff", verticalAlign: "top"}}]);
  expect(result.document.sheets["sheet-1"].rowFormats).toEqual([{start: 4, end: 4, format: {bgColor: "#ffffff", verticalAlign: "top"}}]);
  expect(result.document.sheets["sheet-1"].cells).toHaveLength(3);
  const loaded = loadWorkbookRuntime(result.document, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect(loaded.runtime.snapshot().format("sheet-1", {row: 0, col: 0}).format?.bgColor).toBeUndefined();
    expect(loaded.runtime.snapshot().format("sheet-1", {row: 4, col: 2}).format?.bgColor).toBeUndefined();
  } finally {loaded.runtime.dispose();}

  expect(result.diagnostics).toEqual([
    {severity: "warning", code: "unsupported-cell-style", sheetName: "Axes", message: "Axis formats: 3 source record(s) have borders; axis borders were dropped."},
    {severity: "warning", code: "unsupported-cell-style", sheetName: "Axes", message: "Axis formats: 3 source record(s) use centerContinuous; horizontal alignment was dropped."},
  ]);
});
it("partitions columns at dimension and style boundaries, styles fall-through records and empty rows", async () => {
  const doc = document(), id = doc.sheetOrder[0], sheet = doc.sheets[id];
  sheet.columnFormats = [{start: 3, end: 16383, format: {bgColor: "#ffffff"}}];
  sheet.rowFormats = [{start: 4, end: 5, format: {bold: true, textColor: "#000000"}}];
  sheet.columnWidths = {3: 75};
  sheet.cells = [{row: 0, col: 3, data: {content: {kind: "literal", input: "7", value: {kind: "number", value: 7}}}},
    {row: 4, col: 3, data: {content: {kind: "literal", input: "8", value: {kind: "number", value: 8}}}},
    {row: 1, col: 3, data: {content: {kind: "literal", input: "9", value: {kind: "number", value: 9}}, format: {italic: true}}}];
  doc.results.cells[id] = [{row: 0, col: 3, data: {value: {kind: "number", value: 7}}},
    {row: 1, col: 3, data: {value: {kind: "number", value: 9}}}, {row: 4, col: 3, data: {value: {kind: "number", value: 8}}}];
  const exported = await adapter.export(doc), decoded = (await readXlsx(exported.bytes)).workbook;
  expect(decoded.sheets[0].cells).toHaveLength(3);
  expect(decoded.sheets[0].cells[0]).toEqual({row: 0, col: 3, styleIndex: 1, value: {kind: "number", value: 7}});
  expect(decoded.sheets[0].columns).toEqual([{min: 3, max: 3, width: 10, styleIndex: 1}, {min: 4, max: 16383, styleIndex: 1}]);
  expect(decoded.sheets[0].rows).toEqual([{index: 4, styleIndex: 3}, {index: 5, styleIndex: 3}]);
  expect(decoded.sheets[0].cells).toEqual([
    {row: 0, col: 3, styleIndex: 1, value: {kind: "number", value: 7}},
    {row: 1, col: 3, styleIndex: 2, value: {kind: "number", value: 9}},
    {row: 4, col: 3, styleIndex: 3, value: {kind: "number", value: 8}},
  ]);
  const xml = new TextDecoder().decode((await readOoxmlArchive(exported.bytes)).parts.get("xl/worksheets/sheet1.xml"));
  expect(xml).toContain('<row customFormat="1" r="6" s="3"/>');
  const reopened = await adapter.import(exported.bytes);
  expect(reopened.document.sheets["sheet-1"].columnFormats).toEqual([{start: 3, end: 16383, format: {bgColor: "#ffffff"}}]);
  expect(reopened.document.sheets["sheet-1"].rowFormats).toEqual([{start: 4, end: 5, format: {bold: true, textColor: "#000000"}}]);
});
it("coalesces maximal columns across equal widths and hiding while preserving outline and style boundaries", async () => {
  const doc = document(), sheet = doc.sheets[doc.sheetOrder[0]];
  sheet.columnWidths = {0: 75, 1: 75, 2: 75, 3: 75, 4: 75};
  sheet.hiddenColumns = {2: true, 3: true};
  sheet.columnGroups = [{id: "g", start: 4, end: 4, collapsed: false}];
  sheet.columnFormats = [{start: 0, end: 2, format: {bgColor: "#ffffff"}}];
  const decoded = (await readXlsx((await adapter.export(doc)).bytes)).workbook;
  expect(decoded.sheets[0].columns).toEqual([
    {min: 0, max: 1, width: 10, styleIndex: 1}, {min: 2, max: 2, width: 10, hidden: true, styleIndex: 1},
    {min: 3, max: 3, width: 10, hidden: true}, {min: 4, max: 4, width: 10, outlineLevel: 1},
  ]);
});
it("round-trips generated white full-width and 300 custom rows under small host limits without expansion", async () => {
  const bounded = new RuntimeWorkbookXlsxAdapter({calculationLimits: {maxCellReads: 5000, maxMaterializedCells: 5000}});
  const imported = await bounded.import(await source({columns: [{min: 0, max: 16383, styleIndex: 1}], rows: Array.from({length: 300}, (_, index) => ({index: index * 2, styleIndex: 1}))}));
  expect(work.sizes).toEqual([1, 300]);
  expect(axisImportWork).toEqual({dimensionVisits: 0, outlineVisits: 0});
  const sheet = imported.document.sheets["sheet-1"];
  expect(sheet.columnFormats).toEqual([{start: 0, end: 16383, format: {bgColor: "#ffffff"}}]);
  expect(sheet.rowFormats).toHaveLength(300);
  expect(sheet.rowFormats?.[0]).toEqual({start: 0, end: 0, format: {bgColor: "#ffffff"}});
  expect(sheet.rowFormats?.[299]).toEqual({start: 598, end: 598, format: {bgColor: "#ffffff"}});
  expect(sheet.cells).toEqual([]);
  expect(sheet.gridRows).toBe(100);
  const loaded = loadWorkbookRuntime(imported.document, {calculationLimits: {maxCellReads: 5000, maxMaterializedCells: 5000}}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const viewport = loaded.runtime.snapshot().formats("sheet-1", {start: {row: 0, col: 0}, end: {row: 49, col: 19}});
    expect(viewport).toHaveLength(1000);
    expect(viewport[0].format?.bgColor).toEqual({hex: "#ffffff"});
    expect(viewport[999].format?.bgColor).toEqual({hex: "#ffffff"});
  } finally {loaded.runtime.dispose();}
  const exported = await bounded.export(imported.document), decoded = (await readXlsx(exported.bytes)).workbook.sheets[0];
  expect(decoded.columns).toEqual([{min: 0, max: 16383, styleIndex: 1}]);
  expect(decoded.rows).toHaveLength(300);
  expect(decoded.cells).toEqual([]);
  const reopened = await bounded.import(exported.bytes);
  expect(reopened.document.sheets["sheet-1"].rowFormats).toEqual(sheet.rowFormats);
  expect(reopened.document.sheets["sheet-1"].columnFormats).toEqual(sheet.columnFormats);
  expect(reopened.diagnostics).toEqual([]);
});

it("counts existing unsupported axis export fields by emitted source record", async () => {
  const doc = document(), sheet = doc.sheets[doc.sheetOrder[0]];
  sheet.columnFormats = [{start: 0, end: 16383, format: {wrapStyle: "clip", displayFormat: "0.00", displayFormatSource: "auto"}}];
  sheet.columnWidths = {0: 75};
  sheet.rowFormats = [{start: 4, end: 5, format: {wrapStyle: "clip", displayFormat: "0.00", displayFormatSource: "auto"}}];
  const exported = await adapter.export(doc), decoded = (await readXlsx(exported.bytes)).workbook;
  expect(decoded.sheets[0].columns).toHaveLength(2);
  expect(decoded.sheets[0].rows).toHaveLength(2);
  expect(decoded.sheets[0].cells).toEqual([]);
  expect(exported.diagnostics).toEqual([
    {severity: "warning", code: "unsupported-cell-style", sheetName: "Sheet1", message: "Axis formats: 4 source record(s): Automatically inferred number formats are exported as explicit formats; later cell edits may retain them instead of clearing them."},
    {severity: "warning", code: "unsupported-cell-style", sheetName: "Sheet1", message: "Axis formats: 4 source record(s): Clip text behavior is exported as ordinary unwrapped text."},
    {severity: "warning", code: "dimensions-approximated", sheetName: "Sheet1", message: "Excel column widths and row heights are converted approximately."},
  ]);
});
it("omits empty axis formats after unsupported-only styles are dropped", async () => {
  const result = await adapter.import(await source({columns: [{min: 0, max: 16383, styleIndex: 1}], rows: [{index: 9, styleIndex: 2}]},
    [{}, {border: {left: {style: "thin"}}}, {alignment: {horizontal: "centerContinuous"}}]));
  expect(result.document.sheets["sheet-1"].columnFormats).toBeUndefined();
  expect(result.document.sheets["sheet-1"].rowFormats).toBeUndefined();
  expect(result.document.sheets["sheet-1"].cells).toEqual([]);
  expect(result.diagnostics).toEqual([
    {severity: "warning", code: "unsupported-cell-style", sheetName: "Axes", message: "Axis formats: 1 source record(s) have borders; axis borders were dropped."},
    {severity: "warning", code: "unsupported-cell-style", sheetName: "Axes", message: "Axis formats: 1 source record(s) use centerContinuous; horizontal alignment was dropped."},
  ]);
});

it("clips overlapping styled columns with later source records winning and counted diagnostics", async () => {
  const result = await adapter.import(await source({columns: [
    {min: 3, max: 10, width: 10, styleIndex: 1}, {min: 0, max: 5, width: 20, styleIndex: 2},
    {min: 4, max: 4, width: 30, styleIndex: 3},
  ]}, [{}, {fillColor: "#ffffff"}, {fillColor: "#ffff00"}, {fillColor: "#0000ff"}]));
  expect(result.document.sheets["sheet-1"].columnFormats).toEqual([
    {start: 0, end: 3, format: {bgColor: "#ffff00"}}, {start: 4, end: 4, format: {bgColor: "#0000ff"}},
    {start: 5, end: 5, format: {bgColor: "#ffff00"}}, {start: 6, end: 10, format: {bgColor: "#ffffff"}},
  ]);
  expect(result.document.sheets["sheet-1"].columnWidths).toEqual({0: 145, 1: 145, 2: 145, 3: 145, 4: 215, 5: 145, 6: 75, 7: 75, 8: 75, 9: 75, 10: 75});
  expect(result.diagnostics).toEqual([
    {severity: "warning", code: "unsupported-cell-style", sheetName: "Axes", message: "Axis formats: 2 overlapping column records; later records win."},
    {severity: "warning", code: "dimensions-approximated", sheetName: "Axes", message: "Excel column widths and row heights are converted approximately."},
  ]);
});

it.each([false, true])("imports separate automatic axis fonts as black rather than the red workbook default, counting source records (explicit auto=%s)", async explicitAuto => {
  const archive = await readOoxmlArchive(await source({columns: [{min: 0, max: 16383, styleIndex: 1}], rows: [{index: 4, styleIndex: 1}]}, [{}, {font: {bold: true}}]));
  const parts = new Map(archive.parts), xml = new TextDecoder().decode(parts.get("xl/styles.xml"));
  parts.set("xl/styles.xml", new TextEncoder().encode(xml.replace('rgb="FF000000"', 'rgb="FFCC0000"').replace("<b/>", explicitAuto ? '<b/><color auto="1"/>' : "<b/>")));
  const result = await adapter.import(await writeOoxmlArchive(createOoxmlPackage(parts)));
  expect(result.document.defaultTextColor).toBe("#cc0000");
  expect(result.document.sheets["sheet-1"].columnFormats).toEqual([{start: 0, end: 16383, format: {bold: true, textColor: "#000000"}}]);
  expect(result.document.sheets["sheet-1"].rowFormats).toEqual([{start: 4, end: 4, format: {bold: true, textColor: "#000000"}}]);
  expect(result.diagnostics).toEqual([...(explicitAuto ? [{severity: "warning", code: "unsupported-cell-style", message: "Automatic cell colors use the supported model default."}] : []), {severity: "warning", code: "unsupported-cell-style", sheetName: "Axes", message: "Axis formats: 2 source record(s): Excel automatic colors on separate fonts were imported as explicit black because the workbook has a text default; later default changes and computed HYPERLINK blue will not reach them."}]);
});
it("exports separate axis fonts with the raw workbook default and counted existing color loss", async () => {
  const doc = document(), sheet = doc.sheets[doc.sheetOrder[0]];
  doc.defaultTextColor = "#cc0000";
  sheet.columnFormats = [{start: 0, end: 16383, format: {bold: true}}];
  sheet.rowFormats = [{start: 4, end: 5, format: {italic: true}}];
  sheet.cells = [{row: 0, col: 0, data: {content: {kind: "literal", input: "7", value: {kind: "number", value: 7}}}}];
  doc.results.cells[doc.sheetOrder[0]] = [{row: 0, col: 0, data: {value: {kind: "number", value: 7}}}];
  const before = structuredClone(doc);
  const exported = await adapter.export(doc), decoded = (await readXlsx(exported.bytes)).workbook;
  expect(decoded.sheets[0].columns).toEqual([{min: 0, max: 16383, styleIndex: 1}]);
  expect(decoded.sheets[0].rows).toEqual([{index: 4, styleIndex: 2}, {index: 5, styleIndex: 2}]);
  expect(decoded.sheets[0].cells).toEqual([{row: 0, col: 0, styleIndex: 1, value: {kind: "number", value: 7}}]);
  expect(doc).toEqual(before);
  expect(decoded.styles).toHaveLength(3);
  expect(decoded.styles[1].font).toEqual({bold: true, color: "#cc0000"});
  expect(decoded.styles[2].font).toEqual({italic: true, color: "#cc0000"});
  expect(exported.diagnostics).toEqual([{severity: "warning", code: "unsupported-cell-style", sheetName: "Sheet1", message: "Axis formats: 3 source record(s): Inherited workbook text colors on separate ordinary fonts were exported as explicit copies of the same raw color specification; later default-spec changes will not reach them."}]);
});

it("styles border-only materialisations without creating records on the unowned side of an edge", async () => {
  const doc = document(), sheet = doc.sheets[doc.sheetOrder[0]];
  sheet.columnFormats = [{start: 0, end: 16383, format: {bgColor: "#ffffff"}}];
  sheet.borderEdges = {"v:1:0": {start: {order: 1, style: {color: "#000000", lineStyle: "solid", width: 1}}}};
  const exported = await adapter.export(doc), decoded = (await readXlsx(exported.bytes)).workbook;
  expect(decoded.sheets[0].cells).toEqual([{row: 0, col: 0, styleIndex: 1}]);
  expect(decoded.styles).toHaveLength(3);
  expect(decoded.styles[1]).toEqual({fillColor: "#ffffff", border: {right: {style: "thin", color: "#000000"}}});
  expect(decoded.sheets[0].columns).toEqual([{min: 0, max: 16383, styleIndex: 2}]);
  expect(sheet.cells).toEqual([]);
  expect(exported.diagnostics).toEqual([]);
});

it.each([false, true])("retains the union of losses when mapped-equivalent native runs coalesce (loss first=%s)", async lossFirst => {
  const doc = document(), sheet = doc.sheets[doc.sheetOrder[0]];
  const ordinary = {displayFormat: "0.00"}, lossy = {displayFormat: "0.00", displayFormatSource: "auto" as const};
  sheet.columnFormats = [{start: 0, end: 0, format: lossFirst ? lossy : ordinary}, {start: 1, end: 1, format: lossFirst ? ordinary : lossy}];
  const exported = await adapter.export(doc), decoded = (await readXlsx(exported.bytes)).workbook;
  expect(decoded.sheets[0].columns).toEqual([{min: 0, max: 1, styleIndex: 1}]);
  expect(decoded.styles).toEqual([{}, {numberFormat: "0.00", numberFormatId: 2}]);
  expect(decoded.sheets[0].cells).toEqual([]);
  expect(exported.diagnostics).toEqual([{severity: "warning", code: "unsupported-cell-style", sheetName: "Sheet1", message: "Axis formats: 1 source record(s): Automatically inferred number formats are exported as explicit formats; later cell edits may retain them instead of clearing them."}]);
});

it.each([{bold: false}, {wrapStyle: "overflow" as const}])("retains default-valued row coverage over white columns: %j", async format => {
  const doc = document(), sheet = doc.sheets[doc.sheetOrder[0]];
  sheet.columnFormats = [{start: 0, end: 16383, format: {bgColor: "#ffffff"}}];
  sheet.rowFormats = [{start: 4, end: 4, format}];
  const exported = await adapter.export(doc), decoded = (await readXlsx(exported.bytes)).workbook;
  expect(decoded.sheets[0].rows).toEqual([{index: 4, styleIndex: 2}]);
  const reopened = await adapter.import(exported.bytes);
  expect(reopened.document.sheets["sheet-1"].rowFormats).toEqual([{start: 4, end: 4, format: {indent: 0}}]);
  const loaded = loadWorkbookRuntime(reopened.document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {expect(loaded.runtime.snapshot().format("sheet-1", {row: 4, col: 2}).format?.bgColor).toBeUndefined();}
  finally {loaded.runtime.dispose();}
  expect(exported.diagnostics).toEqual([]);
  expect(reopened.diagnostics).toEqual([]);
});

it("keeps style-only row 599 outside the finite grid while a height grows it", async () => {
  const styled = await adapter.import(await source({rows: [{index: 598, styleIndex: 1}]}));
  const dimensioned = await adapter.import(await source({rows: [{index: 598, styleIndex: 1, height: 20}]}));
  expect(styled.document.sheets["sheet-1"].gridRows).toBe(100);
  expect(styled.document.sheets["sheet-1"].rowFormats).toEqual([{start: 598, end: 598, format: {bgColor: "#ffffff"}}]);
  expect(dimensioned.document.sheets["sheet-1"].gridRows).toBe(599);
  expect(dimensioned.document.sheets["sheet-1"].rowHeights).toEqual({598: 27});
});

it("preserves mapped-empty cell styles, empty c records and default row crossings", async () => {
  const archive = await readOoxmlArchive(await source({columns: [{min: 0, max: 1, styleIndex: 1}],
    rows: [{index: 4, styleIndex: 0}, {index: 5, styleIndex: 2}], cells: [
      {row: 0, col: 0, styleIndex: 2, value: {kind: "number", value: 1}},
      {row: 1, col: 0, styleIndex: 3, value: {kind: "number", value: 2}},
      {row: 2, col: 0, styleIndex: 1, value: {kind: "number", value: 3}},
    ]}, [{}, {fillColor: "#ffffff"}, {}, {numberFormat: "General"}]));
  const parts = new Map(archive.parts), key = "xl/worksheets/sheet1.xml";
  parts.set(key, new TextEncoder().encode(new TextDecoder().decode(parts.get(key)).replace('<sheetData>', '<sheetData><row r="4"><c r="A4"/></row>')));
  const imported = await adapter.import(await writeOoxmlArchive(createOoxmlPackage(parts)));
  expect(imported.document.sheets["sheet-1"].cells).toHaveLength(4);
  expect(imported.document.sheets["sheet-1"].rowFormats).toEqual([{start: 4, end: 5, format: {}}]);
  expect(imported.diagnostics).toEqual([]);
});

it("round-trips Excel-shaped width-bearing E:XFD as one column and one style run", async () => {
  const archive = await readOoxmlArchive(await source({columns: [{min: 4, max: 16383, width: 10.83, styleIndex: 1}]}));
  const parts = new Map(archive.parts), key = "xl/worksheets/sheet1.xml";
  parts.set(key, new TextEncoder().encode(new TextDecoder().decode(parts.get(key)).replace(' customWidth="1"', '')));
  expect(new TextDecoder().decode(parts.get(key))).toContain('<col max="16384" min="5" style="1" width="10.83"/>');
  const imported = await adapter.import(await writeOoxmlArchive(createOoxmlPackage(parts))), sheet = imported.document.sheets["sheet-1"];
  expect(sheet.columnFormats).toEqual([{start: 4, end: 16383, format: {bgColor: "#ffffff"}}]);
  expect(sheet.gridCols).toBe(16384);
  expect(axisImportWork).toEqual({dimensionVisits: 16380, outlineVisits: 0});
  expect(Object.keys(sheet.columnWidths)).toHaveLength(16380);
  expect(sheet.columnWidths[4]).toBe(81); expect(sheet.columnWidths[16383]).toBe(81);
  const exported = await adapter.export(imported.document), decoded = (await readXlsx(exported.bytes)).workbook;
  expect(decoded.sheets[0].columns).toEqual([{min: 4, max: 16383, width: 10.857142857142858, styleIndex: 1}]);
  const reopened = await adapter.import(exported.bytes);
  expect(reopened.document.sheets["sheet-1"].columnFormats).toEqual(sheet.columnFormats);
});

it.each(["row", "column"] as const)("preserves manual and formula hyperlink colour with inherited %s fonts", async axis => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, links = new RuntimeWorkbookXlsxAdapter(options);
  const doc = document(), id = doc.sheetOrder[0], sheet = doc.sheets[id];
  doc.defaultTextColor = "#cc0000";
  if (axis === "row") sheet.rowFormats = [{start: 0, end: 0, format: {bold: true}}];
  else sheet.columnFormats = [{start: 0, end: 1, format: {italic: true}}];
  const loaded = loadWorkbookRuntime(doc, options, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  expect((await loaded.runtime.execute({kind: "cells.write", sheetId: id, writes: [
    {row: 0, col: 0, input: "Manual"}, {row: 0, col: 1, input: '=HYPERLINK("https://example.test/formula","Formula")'},
  ]})).status).toBe("committed");
  expect((await loaded.runtime.execute({kind: "cells.annotate", sheetId: id, writes: [
    {row: 0, col: 0, hyperlink: {kind: "external", target: "https://example.test/manual"}},
  ]})).status).toBe("committed");
  let exported;
  try {
    expect([0, 1].map(col => loaded.runtime.snapshot().format(id, {row: 0, col}).format?.textColor)).toEqual([{hex: "#0563c1"}, {hex: "#0563c1"}]);
    exported = await links.export(loaded.runtime.snapshot().document());
  } finally {loaded.runtime.dispose();}
  const decoded = (await readXlsx(exported.bytes)).workbook;
  expect(decoded.sheets[0].cells).toHaveLength(2);
  expect(decoded.sheets[0].cells.map(cell => decoded.styles[cell.styleIndex ?? 0].font)).toEqual(axis === "row"
    ? [{bold: true}, {bold: true, color: {kind: "theme", slot: "hlink"}}]
    : [{italic: true}, {italic: true, color: {kind: "theme", slot: "hlink"}}]);
  expect(exported.diagnostics.filter(item => item.code === "hyperlinks")).toEqual([
    {severity: "warning", code: "hyperlinks", message: "Colorless hyperlink fonts retain the supported hyperlink presentation; Excel named hyperlink styles are not preserved."},
    {severity: "warning", code: "hyperlinks", message: "Inherited formula hyperlink fonts were exported with the hyperlink theme color; their computed color behavior is not preserved."},
  ]);
  const reopened = await links.import(exported.bytes), restored = loadWorkbookRuntime(reopened.document, options, () => {});
  expect(restored.status).toBe("loaded"); if (restored.status !== "loaded") throw Error(restored.message);
  try {expect([0, 1].map(col => restored.runtime.snapshot().format("sheet-1", {row: 0, col}).format?.textColor)).toEqual([{hex: "#0563c1"}, {hex: "#0563c1"}]);}
  finally {restored.runtime.dispose();}
});

it("counts a later bridge once and lets a later default column clear older style coverage", async () => {
  const bridged = await adapter.import(await source({columns: [
    {min: 0, max: 0, styleIndex: 1}, {min: 2, max: 2, styleIndex: 1}, {min: 0, max: 2, styleIndex: 1},
  ]}));
  expect(bridged.document.sheets["sheet-1"].columnFormats).toEqual([{start: 0, end: 2, format: {bgColor: "#ffffff"}}]);
  expect(bridged.diagnostics).toEqual([{severity: "warning", code: "unsupported-cell-style", sheetName: "Axes", message: "Axis formats: 1 overlapping column records; later records win."}]);
  const cleared = await adapter.import(await source({columns: [{min: 0, max: 4, styleIndex: 1}, {min: 2, max: 2, styleIndex: 0}]}));
  expect(cleared.document.sheets["sheet-1"].columnFormats).toEqual([
    {start: 0, end: 1, format: {bgColor: "#ffffff"}}, {start: 3, end: 4, format: {bgColor: "#ffffff"}},
  ]);
  expect(cleared.diagnostics).toEqual([{severity: "warning", code: "unsupported-cell-style", sheetName: "Axes", message: "Axis formats: 1 overlapping column records; later records win."}]);
});

it("imports explicit-default C5, empty C6 and Excel probe K5/K6 without axis fill", async () => {
  const archive = await readOoxmlArchive(await source({columns: [{min: 2, max: 2, styleIndex: 1}, {min: 10, max: 10, styleIndex: 1}],
    cells: [{row: 4, col: 2, value: {kind: "number", value: 1}}]}, [{}, {fillColor: "#00ff00"}, {border: {left: {style: "thin"}}}]));
  const parts = new Map(archive.parts), key = "xl/worksheets/sheet1.xml";
  const xml = new TextDecoder().decode(parts.get(key));
  parts.set(key, new TextEncoder().encode(xml.replace(/<sheetData>[\s\S]*?<\/sheetData>/,
    '<sheetData><row r="5"><c r="C5" s="0"><v>1</v></c><c r="K5"><v>1</v></c></row>' +
    '<row r="6"><c r="A6"/><c r="C6"/><c r="K6"/></row><row r="7"><c r="C7" s="2"><v>2</v></c></row></sheetData>')));
  const imported = await adapter.import(await writeOoxmlArchive(createOoxmlPackage(parts)));
  expect(imported.document.sheets["sheet-1"].cells).toHaveLength(5);
  expect(imported.diagnostics.filter(warning => warning.message.includes("explicit-default"))).toEqual([]);
  const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    for (const coord of [{row: 4, col: 2}, {row: 5, col: 2}, {row: 4, col: 10}, {row: 5, col: 10}, {row: 6, col: 2}]) {
      expect(loaded.runtime.snapshot().cell("sheet-1", coord)?.format).toEqual({});
      expect(loaded.runtime.snapshot().format("sheet-1", coord).format?.bgColor).toBeUndefined();
    }
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 5, col: 0})).toBeUndefined();
    const saved = await adapter.export(loaded.runtime.snapshot().document());
    const readback = await readXlsx(saved.bytes);
    expect(readback.workbook.sheets[0].cells).toHaveLength(5);
    expect(readback.workbook.sheets[0].cells.find(cell => cell.row === 5 && cell.col === 2)).toEqual({row: 5, col: 2});
    const roundtrip = await adapter.import(saved.bytes);
    expect(roundtrip.document.sheets["sheet-1"].cells.map(cell => cell.data.format)).toEqual([{}, {}, {}, {}, {}]);
  } finally {loaded.runtime.dispose();}
});

it("exports cleared value and record-less cells as explicit default and reloads without fill", async () => {
  const doc = document(), id = "sheet-1", c5 = {row: 4, col: 2};
  doc.sheets[id].columnFormats = [{start: 2, end: 2, format: {bgColor: "#00ff00"}}];
  const loaded = loadWorkbookRuntime(doc, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    await loaded.runtime.execute({kind: "cells.write", sheetId: id, writes: [{...c5, input: "7"}]});
    await loaded.runtime.execute({kind: "cells.format", sheetId: id, writes: [{...c5, format: {bold: true}}]});
    await loaded.runtime.execute({kind: "cells.clearFormatting", sheetId: id, ranges: [{start: c5, end: {row: 5, col: 2}}]});
    const saved = await adapter.export(loaded.runtime.snapshot().document());
    const imported = await adapter.import(saved.bytes);
    expect(imported.document.sheets[id].cells).toHaveLength(2);
    const reloaded = loadWorkbookRuntime(imported.document, {}, () => {});
    if (reloaded.status !== "loaded") throw Error(reloaded.message);
    try {
      expect(reloaded.runtime.snapshot().cell(id, c5)?.format).toEqual({});
      expect(reloaded.runtime.snapshot().cell(id, {row: 5, col: 2})).toMatchObject({input: "", format: {}});
      expect(reloaded.runtime.snapshot().format(id, c5).format?.bgColor).toBeUndefined();
      expect(reloaded.runtime.snapshot().format(id, {row: 5, col: 2}).format?.bgColor).toBeUndefined();
    } finally {reloaded.runtime.dispose();}
  } finally {loaded.runtime.dispose();}
});

it.each([true, false])("imports customFormat default row sparsely (styled columns=%s)", async columns => {
  const bytes = await source({columns: columns ? [{min: 2, max: 2, styleIndex: 1}] : [], rows: [{index: 4, styleIndex: 0}],
    cells: [{row: 4, col: 2, styleIndex: 0, value: {kind: "string", value: "c5"}}]}, [{}, {fillColor: "#ffff00"}]);
  const result = await adapter.import(bytes), sheet = result.document.sheets["sheet-1"];
  expect(sheet.rowFormats).toEqual(columns ? [{start: 4, end: 4, format: {}}] : undefined);
  expect(Object.hasOwn(sheet, "rowFormats")).toBe(columns);
  expect(sheet.cells).toHaveLength(1); expect(sheet.cells[0].data.format).toBeUndefined();
  expect(result.diagnostics).toEqual([]);
  const loaded = loadWorkbookRuntime(result.document, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {expect(loaded.runtime.snapshot().format("sheet-1", {row: 4, col: 2}).format?.bgColor).toBeUndefined();}
  finally {loaded.runtime.dispose();}
});
it("exports explicit-default row 5 with customFormat and s=0 and round-trips its native runs exactly", async () => {
  const doc = document(), sheet = doc.sheets["sheet-1"];
  sheet.columnFormats = [{start: 2, end: 2, format: {bgColor: "#ffff00"}}];
  sheet.rowFormats = [{start: 4, end: 4, format: {}}];
  const exported = await adapter.export(doc), archive = await readOoxmlArchive(exported.bytes);
  expect(new TextDecoder().decode(archive.parts.get("xl/worksheets/sheet1.xml"))).toContain('<row customFormat="1" r="5" s="0"/>');
  const imported = await adapter.import(exported.bytes);
  expect(imported.document.sheets["sheet-1"].rowFormats).toEqual([{start: 4, end: 4, format: {}}]);
  expect(imported.document.sheets["sheet-1"].cells).toEqual([]);
  expect(exported.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
});

it("round-trips whole-column Clear defaults beyond the original grid", async () => {
  const seed = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  const doc: WorkbookDocument = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  const sheetId = "sheet-1";
  doc.sheets[sheetId].rowFormats = [{start: 6, end: 6, format: {bgColor: "#0000FF"}}, {start: 500, end: 500, format: {bold: true}}];
  const loaded = loadWorkbookRuntime(doc, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect((await loaded.runtime.execute({kind: "cells.clearFormatting", sheetId,
      ranges: [{start: {row: 0, col: 2}, end: {row: 1048575, col: 2}}]})).status).toBe("committed");
    const saved = loaded.runtime.snapshot().document().sheets[sheetId];
    const imported = await adapter.import((await adapter.export(loaded.runtime.snapshot().document())).bytes);
    const sheet = imported.document.sheets[sheetId];
    // XLSX full fonts materialize the workbook text default (documented loss).
    expect(saved.rowFormats).toEqual([{start: 6, end: 6, format: {bgColor: "#0000ff"}}, {start: 500, end: 500, format: {bold: true}}]);
    expect(sheet.rowFormats).toEqual([{start: 6, end: 6, format: {bgColor: "#0000ff"}},
      {start: 500, end: 500, format: {bold: true, textColor: {kind: "theme", slot: "dk1"}}}]);
    expect(sheet.cells).toEqual([
      {row: 500, col: 2, data: {content: {kind: "literal", input: "", value: null}, format: {}}},
      {row: 6, col: 2, data: {content: {kind: "literal", input: "", value: null}, format: {}}},
    ]);
    expect(sheet.cells).toEqual(saved.cells);
  } finally {loaded.runtime.dispose();}
});
