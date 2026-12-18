import {expect, it} from "vitest";
import {createOoxmlPackage, readOoxmlArchive, writeOoxmlArchive} from "@msheet/ooxml";
import {encodeXlsxCoreWorkbook, type XlsxCoreFontRecord, type XlsxCoreWorkbookRecord} from "@msheet/xlsx";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format";
import type {CellFormat, CellTextRun} from "@msheet/core/types";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";
import {mapDecodedXlsxWorkbook} from "../xlsx-codec";
import {decodeXlsxCoreWorkbook} from "@msheet/xlsx";
import {exportCellTextRuns, importCellTextRuns} from "../xlsx-cell-text-runs";
import {WarningBag} from "../xlsx-codec-shared";

const black = "#000000";
const defaultFont = {family: "Calibri", size: 11, color: black};
const ownFont = {family: "Arial", size: 16, italic: true, color: "#0000ff"};
const ownRPr = '<i/><sz val="16"/><color rgb="FF0000FF"/><rFont val="Arial"/>';
function fixture(xml: string, font: XlsxCoreFontRecord | null = ownFont, options: {font0Theme?: boolean; noStyles?: boolean; formula?: boolean; secondCell?: boolean; boldFont0?: boolean; font0Properties?: string} = {}) {
  const source: XlsxCoreWorkbookRecord = {dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
    styles: [{}, ...(font ? [{font}] : [])], sheets: [{name: "Rich", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      rows: [], columns: [], merges: [], cells: [{row: 0, col: 0, ...(font ? {styleIndex: 1} : {}), value: {kind: "string", value: "abcd"}},
        ...(options.formula || options.secondCell ? [{row: 1, col: 0, value: {kind: "string" as const, value: "abcd"}}] : [])]}]};
  const parts = new Map(encodeXlsxCoreWorkbook(source).parts);
  parts.set("xl/sharedStrings.xml", new TextEncoder().encode(`<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si>${xml}</si></sst>`));
  if (options.font0Properties) {
    parts.set("xl/styles.xml", new TextEncoder().encode(new TextDecoder().decode(parts.get("xl/styles.xml")).replace("<font>", `<font>${options.font0Properties}`)));
  }
  if (options.boldFont0) {
    parts.set("xl/styles.xml", new TextEncoder().encode(new TextDecoder().decode(parts.get("xl/styles.xml")).replace("<font>", "<font><b/>")));
  }
  if (options.font0Theme) {
    const styles = new TextDecoder().decode(parts.get("xl/styles.xml"));
    parts.set("xl/styles.xml", new TextEncoder().encode(styles.replace('<color rgb="FF000000"/>', '<color theme="1"/>')));
  }
  if (options.noStyles) {
    parts.delete("xl/styles.xml");
    const types = new TextDecoder().decode(parts.get("[Content_Types].xml"));
    parts.set("[Content_Types].xml", new TextEncoder().encode(types.replace(/<Override\b[^>]*PartName="\/xl\/styles.xml"[^>]*\/>/, '')));
    const rel = new TextDecoder().decode(parts.get("xl/_rels/workbook.xml.rels"));
    parts.set("xl/_rels/workbook.xml.rels", new TextEncoder().encode(rel.replace(/<Relationship\b[^>]*Type="[^"]*\/styles"[^>]*\/>/, '')));
  }
  if (options.formula) {
    const sheet = new TextDecoder().decode(parts.get("xl/worksheets/sheet1.xml"));
    parts.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(sheet.replace('<c r="A2" t="s">', '<c r="A2" t="s"><f>"abcd"</f>')));
  }
  return createOoxmlPackage(parts);
}
function mapped(xml: string, font?: XlsxCoreFontRecord | null, options?: Parameters<typeof fixture>[2]) {
  return mapDecodedXlsxWorkbook(decodeXlsxCoreWorkbook(fixture(xml, font, options)));
}
const x9Runs = [{text: "ab", font: {bold: true, italic: false, fontFamily: "Calibri", fontSize: 11, textColor: black}}, {text: "cd", font: {italic: false, fontFamily: "Calibri", fontSize: 11, textColor: black}}];
it("X9 completes rPr and subsequent fontless runs against font 0", () => {
  const imported = mapped('<r><rPr><b/></rPr><t>ab</t></r><r><t>cd</t></r>');
  expect(Object.keys(imported.state.sheets)).toEqual(["sheet-1"]);
  expect(Object.keys(imported.state.sheets["sheet-1"].cells)).toEqual(["0,0"]);
  expect(imported.state.sheets["sheet-1"].cells["0,0"].richText).toEqual(x9Runs);
  expect(imported.warnings).toEqual([]);
});
it("leading empty rPr inherits the cell, and explicit bold off remains an override", () => {
  expect(mapped('<r><rPr/><t>ab</t></r><r><t>cd</t></r>').state.sheets["sheet-1"].cells["0,0"].richText).toBeUndefined();
  const imported = mapped('<r><rPr><b val="0"/><sz val="11"/><color rgb="FF000000"/><rFont val="Calibri"/></rPr><t>ab</t></r><r><t>cd</t></r>', {...defaultFont, bold: true});
  expect(imported.state.sheets["sheet-1"].cells["0,0"].richText).toEqual([{text: "abcd", font: {bold: false}}]);
  expect(imported.warnings).toEqual([]);
});
it("canonicalises Excel full rPr to plain and normalises absent own colour against font 0", () => {
  const full = mapped(`<r><rPr>${ownRPr}</rPr><t>ab</t></r><r><rPr>${ownRPr}</rPr><t>cd</t></r>`);
  expect(full.state.sheets["sheet-1"].cells["0,0"].richText).toBeUndefined();
  expect(full.warnings).toEqual([]);
  const theme = mapped('<r><rPr><i/><sz val="16"/><rFont val="Arial"/><color theme="1"/></rPr><t>ab</t></r><r><t>cd</t></r>', {family: "Arial", size: 16, italic: true}, {font0Theme: true});
  expect(theme.state.defaultTextColor).toEqual({kind: "theme", slot: "dk1"});
  expect(theme.state.sheets["sheet-1"].cells["0,0"].richText).toEqual([{text: "ab"}, {text: "cd", font: {italic: false, fontFamily: "Calibri", fontSize: 11}}]);
  expect(theme.warnings.filter(warning => warning.code === "rich-text")).toEqual([]);
});
it("omits redundant defaults with font 0 cells and workbooks with no styles", () => {
  expect(mapped('<r><rPr><b/><sz val="11"/><rFont val="Calibri"/></rPr><t>ab</t></r><r><t>cd</t></r>', null).state.sheets["sheet-1"].cells["0,0"].richText).toEqual([{text: "ab", font: {bold: true}}, {text: "cd"}]);
  const imported = mapped('<r><rPr><b/></rPr><t>ab</t></r><r><t>cd</t></r>', null, {noStyles: true});
  expect(imported.state.sheets["sheet-1"].cells["0,0"].richText).toEqual([{text: "ab", font: {bold: true}}, {text: "cd"}]);
  expect(imported.warnings).toEqual([]);
});
it("maps subscript and baseline and merges adjacent equal fonts while dropping empty runs", () => {
  const warnings = new WarningBag();
  expect(importCellTextRuns([{text: "a", font: {vertAlign: "subscript"}}, {text: "b", font: {vertAlign: "subscript"}}, {text: "", font: {}}, {text: "cd", font: {vertAlign: "baseline"}}], "abcd", undefined, defaultFont, warnings, "Rich"))
    .toEqual([{text: "ab", font: {vertAlign: "subscript"}}, {text: "cd"}]);
  expect(warnings.values()).toEqual([]);
});
it("emits underline and effects diagnostics exactly once per sheet across cells", () => {
  const imported = mapped('<r><rPr><u val="double"/><shadow/></rPr><t>ab</t></r><r><rPr><u val="doubleAccounting"/><outline/><condense/><extend/></rPr><t>cd</t></r>', defaultFont, {secondCell: true});
  expect(Object.keys(imported.state.sheets["sheet-1"].cells)).toEqual(["0,0", "1,0"]);
  expect(imported.state.sheets["sheet-1"].cells["0,0"].richText).toEqual([{text: "abcd", font: {underline: true}}]);
  expect(imported.state.sheets["sheet-1"].cells["1,0"].richText).toEqual([{text: "abcd", font: {underline: true}}]);
  expect(imported.warnings).toEqual([
    {code: "rich-text", sheetName: "Rich", message: "Double and accounting underlines in rich text are imported as a single underline."},
    {code: "rich-text", sheetName: "Rich", message: "Outline, shadow, condense and extend effects in rich text are not preserved."},
  ]);
});
it("B6 drops text mismatches without throwing and dedupes the literal diagnostic", () => {
  const warnings = new WarningBag();
  expect(importCellTextRuns([{text: "wrong", font: {bold: true}}], "final", undefined, defaultFont, warnings, "Rich")).toBeUndefined();
  expect(importCellTextRuns([{text: "other"}], "final", undefined, defaultFont, warnings, "Rich")).toBeUndefined();
  expect(warnings.values()).toEqual([{code: "rich-text", sheetName: "Rich", message: "Rich text formatting was dropped where its text did not match the cell value."}]);
});
it("public runtime import authors runs only on literal text and native save preserves them", async () => {
  const adapter = new RuntimeWorkbookXlsxAdapter({});
  const imported = await adapter.import(await writeOoxmlArchive(fixture('<r><rPr><b/></rPr><t>ab</t></r><r><t>cd</t></r>', ownFont, {formula: true})));
  expect(imported.document.sheets["sheet-1"].cells).toHaveLength(2);
  expect(imported.document.sheets["sheet-1"].cells[0].data).toEqual({format: {italic: true, fontFamily: "Arial", fontSize: 16, textColor: "#0000ff"}, content: {kind: "literal", input: "abcd", value: "abcd", source: {kind: "text"}, runs: x9Runs}});
  expect(imported.document.sheets["sheet-1"].cells[1].data.content).toEqual({kind: "formula", formula: '="abcd"'});
  expect(imported.document.sheets["sheet-1"].cells[1].data).not.toHaveProperty("richText");
  const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.richText).toEqual(x9Runs);
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.richText).toBeUndefined();
    const native = new RuntimeMsheetFormatAdapter({});
    const restored = await native.import((await native.export(loaded.runtime.snapshot().document())).bytes);
    expect(restored.document.sheets["sheet-1"].cells).toEqual(imported.document.sheets["sheet-1"].cells);
  } finally {loaded.runtime.dispose();}
});

async function exportRuns(runs: readonly CellTextRun[], format?: CellFormat, columnSize?: number, defaultTextColor = black) {
  const runtime = createWorkbookRuntime({}, () => {});
  const base = runtime.snapshot().document();
  runtime.dispose();
  const document = {...base, defaultTextColor, sheets: {...base.sheets, "sheet-1": {...base.sheets["sheet-1"],
    ...(columnSize ? {columnFormats: [{start: 0, end: 0, format: {fontSize: columnSize}}]} : {}),
    cells: [{row: 0, col: 0, data: {content: {kind: "literal" as const, input: "abcd", value: "abcd", source: {kind: "text" as const}, runs}, ...(format ? {format} : {})}}],
  }}};
  const loaded = loadWorkbookRuntime(document, {resultAgreement: "recompute"}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const adapter = new RuntimeWorkbookXlsxAdapter({});
    const exported = await adapter.export(loaded.runtime.snapshot().document());
    const archive = await readOoxmlArchive(exported.bytes);
    const imported = await adapter.import(exported.bytes);
    const bridge = mapDecodedXlsxWorkbook(decodeXlsxCoreWorkbook(archive));
    const cell = imported.document.sheets["sheet-1"].cells[0];
    const content = {...cell.data.content, runs: bridge.state.sheets["sheet-1"].cells["0,0"].richText};
    const rawDocument = {...imported.document, sheets: {...imported.document.sheets, "sheet-1": {
      ...imported.document.sheets["sheet-1"], cells: [{...cell, data: {...cell.data, content}}],
    }}};
    // The public loader applies decodeDocumentContent to the adapter's raw output.
    const decoded = loadWorkbookRuntime(rawDocument, {}, () => {});
    if (decoded.status !== "loaded") throw Error(decoded.message);
    try {
      expect(decoded.runtime.snapshot().document().sheets["sheet-1"].cells).toHaveLength(1);
      expect(decoded.runtime.snapshot().document().sheets["sheet-1"].cells[0].data.content).toEqual(content);
    } finally {decoded.runtime.dispose();}
    return {xml: new TextDecoder().decode(archive.parts.get("xl/sharedStrings.xml")), exported, imported};
  } finally {loaded.runtime.dispose();}
}
it("B7 exports complete rPr using the registered own cell font and no scheme", async () => {
  const {xml, exported} = await exportRuns([{text: "ab", font: {bold: true}}, {text: "cd"}], {fontSize: 16, italic: true});
  expect(xml).toContain('<r><rPr><b/><i/><sz val="16"/><color rgb="FF000000"/><rFont val="Calibri"/></rPr><t xml:space="preserve">ab</t></r><r><rPr><i/><sz val="16"/><color rgb="FF000000"/><rFont val="Calibri"/></rPr><t xml:space="preserve">cd</t></r>');
  expect(xml).not.toContain("<scheme");
  expect(exported.diagnostics.filter(warning => warning.code === "rich-text")).toEqual([]);
});
it("T-d export completion uses inherited column font size", async () => {
  const {xml} = await exportRuns([{text: "ab", font: {bold: true}}, {text: "cd"}], undefined, 16);
  expect(xml).toContain('<rPr><b/><sz val="16"/><color rgb="FF000000"/><rFont val="Calibri"/></rPr>');
});
it.each([
  ["bold", {bold: true}, {bold: true}],
  ["size", {fontSize: 14}, {fontSize: 14}],
  ["theme tint", {textColor: {kind: "theme", slot: "accent1", tint: 0.25}}, {textColor: {kind: "theme", slot: "accent1", tint: 0.25}}],
  ["underline and strike", {underline: true, strikethrough: true}, {underline: true, strikethrough: true}],
  ["superscript", {vertAlign: "superscript"}, {vertAlign: "superscript"}],
  ["family", {fontFamily: "Arial"}, {fontFamily: "Arial"}],
  ["redundant false", {bold: false, italic: true}, {italic: true}],
] as const)("round-trips %s with canonical runs and no rich-text diagnostic", async (_name, font, expected) => {
  const {xml, imported} = await exportRuns([{text: "ab", font}, {text: "cd"}]);
  expect(imported.document.sheets["sheet-1"].cells).toHaveLength(1);
  expect(imported.document.sheets["sheet-1"].cells[0].data.content).toEqual({kind: "literal", input: "abcd", value: "abcd", source: {kind: "text"}, runs: [{text: "ab", font: expected}, {text: "cd"}]});
  expect(imported.diagnostics.filter(warning => warning.code === "rich-text")).toEqual([]);
  if ("vertAlign" in font) expect(xml).toContain('<vertAlign val="superscript"/>');
});
it("round-trips a cell with its own font plus runs", async () => {
  const {imported} = await exportRuns([{text: "ab", font: {bold: true}}, {text: "cd"}], {fontSize: 16, italic: true, fontFamily: "Arial", textColor: "#0000ff"});
  expect(imported.document.sheets["sheet-1"].cells).toHaveLength(1);
  expect(imported.document.sheets["sheet-1"].cells[0].data.content).toEqual({kind: "literal", input: "abcd", value: "abcd", source: {kind: "text"}, runs: [{text: "ab", font: {bold: true}}, {text: "cd"}]});
  expect(imported.diagnostics.filter(warning => warning.code === "rich-text")).toEqual([]);
});
it("never exports runs for formula cells, spill children or non-string values", async () => {
  const {stateCellToCore} = await import("../xlsx-codec-cells-styles");
  const runs = [{text: "ab", font: {bold: true}}, {text: "cd"}];
  expect(stateCellToCore({input: '="abcd"', value: "abcd", source: {kind: "formula"}, richText: runs}, 0, 0, 0))
    .toEqual({row: 0, col: 0, value: {kind: "string", value: "abcd"}, formula: {kind: "dynamic-array", expression: '"abcd"', reference: "A1"}});
  expect(stateCellToCore({input: "", value: "abcd", spill: {kind: "child", anchor: {row: 0, col: 0}}, richText: runs}, 1, 0, 0))
    .toEqual({row: 1, col: 0, value: {kind: "string", value: "abcd"}});
  expect(stateCellToCore({input: "TRUE", value: true, richText: runs}, 0, 0, 0))
    .toEqual({row: 0, col: 0, value: {kind: "boolean", value: true}});
});
it("compares normalised colours structurally before canonicalisation", () => {
  const warnings = new WarningBag();
  expect(importCellTextRuns([{text: "ab", font: {color: "#000000"}}, {text: "cd", font: {color: "#000"}}], "abcd", {textColor: "#000"}, defaultFont, warnings, "Rich")).toBeUndefined();
  expect(importCellTextRuns([{text: "ab", font: {color: {kind: "theme", slot: "accent1", tint: 0}}}, {text: "cd"}], "abcd", {textColor: {kind: "theme", slot: "accent1"}}, defaultFont, warnings, "Rich")).toEqual([{text: "ab"}, {text: "cd", font: {textColor: black}}]);
  expect(warnings.values()).toEqual([]);
});

it("X9 compares against the real nonzero font when font 0 is bold", () => {
  const imported = mapped('<r><rPr><vertAlign val="baseline"/></rPr><t>ab</t></r><r><t>cd</t></r>', {family: "Arial", size: 11}, {boldFont0: true});
  expect(Object.keys(imported.state.sheets["sheet-1"].cells)).toEqual(["0,0"]);
  expect(imported.state.sheets["sheet-1"].cells["0,0"].richText).toEqual([{text: "abcd", font: {bold: true, fontFamily: "Calibri"}}]);
  expect(imported.warnings).toEqual([{code: "unsupported-cell-style", message: "Excel automatic colors on separate fonts were imported as explicit black because the workbook has a text default; later default changes and computed HYPERLINK blue will not reach them."}]);
});
it.each([["italic", "<i/>"], ["underline", "<u/>"], ["strikethrough", "<strike/>"]] as const)("X9 treats absent %s on a nonzero font as off", (key, property) => {
  const imported = mapped('<r><rPr><vertAlign val="baseline"/></rPr><t>ab</t></r><r><t>cd</t></r>', {family: "Arial", size: 11, color: black}, {font0Properties: property});
  expect(Object.keys(imported.state.sheets["sheet-1"].cells)).toEqual(["0,0"]);
  expect(imported.state.sheets["sheet-1"].cells["0,0"].richText).toEqual([{text: "abcd", font: {[key]: true, fontFamily: "Calibri"}}]);
  expect(imported.warnings).toEqual([]);
});
it("X9 preserves explicit bold off on a cell using bold font 0", () => {
  const imported = mapped('<r><rPr><b val="0"/></rPr><t>ab</t></r><r><t>cd</t></r>', null, {boldFont0: true});
  expect(Object.keys(imported.state.sheets["sheet-1"].cells)).toEqual(["0,0"]);
  expect(imported.state.sheets["sheet-1"].cells["0,0"].richText).toEqual([{text: "ab", font: {bold: false}}, {text: "cd"}]);
  expect(imported.warnings).toEqual([]);
});
it.each(["bold", "italic", "underline", "strikethrough"] as const)("exports explicit %s off against an on cell and round-trips the override", async key => {
  const {xml, imported} = await exportRuns([{text: "ab", font: {[key]: false}}, {text: "cd"}], {[key]: true});
  expect(xml).toContain('<rPr><sz val="11"/><color rgb="FF000000"/><rFont val="Calibri"/></rPr>');
  expect(imported.document.sheets["sheet-1"].cells).toHaveLength(1);
  expect(imported.document.sheets["sheet-1"].cells[0].data.content).toEqual({kind: "literal", input: "abcd", value: "abcd", source: {kind: "text"}, runs: [{text: "ab", font: {[key]: false}}, {text: "cd"}]});
  expect(imported.diagnostics.filter(warning => warning.code === "rich-text")).toEqual([]);
});
it("exports a run without a colour override using the non-black font-0 colour", async () => {
  const {xml, exported, imported} = await exportRuns([{text: "ab", font: {bold: true}}, {text: "cd"}], undefined, undefined, "#336699");
  const parts = (await readOoxmlArchive(exported.bytes)).parts;
  const styles = new TextDecoder().decode(parts.get("xl/styles.xml"));
  expect(styles).toContain('<font><sz val="11"/><color rgb="FF336699"/><name val="Calibri"/>');
  expect(xml).toContain('<rPr><b/><sz val="11"/><color rgb="FF336699"/><rFont val="Calibri"/></rPr>');
  expect(imported.document.defaultTextColor).toBe("#336699");
  expect(imported.document.sheets["sheet-1"].cells).toHaveLength(1);
  expect(imported.document.sheets["sheet-1"].cells[0].data.content).toEqual({kind: "literal", input: "abcd", value: "abcd", source: {kind: "text"}, runs: [{text: "ab", font: {bold: true}}, {text: "cd"}]});
});
const underlineWarning = "Double and accounting underlines in rich text are imported as a single underline.";
const effectsWarning = "Outline, shadow, condense and extend effects in rich text are not preserved.";
it.each([
  ["outline", "<outline/>", undefined, effectsWarning], ["shadow", "<shadow/>", undefined, effectsWarning],
  ["condense", "<condense/>", undefined, effectsWarning], ["extend", "<extend/>", undefined, effectsWarning],
  ["double", '<u val="double"/>', [{text: "ab", font: {underline: true}}, {text: "cd"}], underlineWarning],
  ["singleAccounting", '<u val="singleAccounting"/>', [{text: "ab", font: {underline: true}}, {text: "cd"}], underlineWarning],
  ["doubleAccounting", '<u val="doubleAccounting"/>', [{text: "ab", font: {underline: true}}, {text: "cd"}], underlineWarning],
])("diagnoses %s alone with exactly one warning", (_name, property, expected, message) => {
  const imported = mapped(`<r><rPr>${property}</rPr><t>ab</t></r><r><t>cd</t></r>`, null);
  expect(Object.keys(imported.state.sheets["sheet-1"].cells)).toEqual(["0,0"]);
  expect(imported.state.sheets["sheet-1"].cells["0,0"].richText).toEqual(expected);
  expect(imported.warnings).toEqual([{code: "rich-text", sheetName: "Rich", message}]);
});
it("dedupes exactly one exact rich-text warning per sheet across two cells on two sheets", () => {
  const decoded = decodeXlsxCoreWorkbook(fixture('<r><rPr><u val="double"/></rPr><t>ab</t></r><r><t>cd</t></r>', null, {secondCell: true}));
  const sheet = decoded.workbook.sheets[0];
  const imported = mapDecodedXlsxWorkbook({...decoded, workbook: {...decoded.workbook, sheets: [sheet, {...sheet, name: "Other"}]}});
  expect(Object.keys(imported.state.sheets)).toEqual(["sheet-1", "sheet-2"]);
  for (const id of ["sheet-1", "sheet-2"]) {
    expect(Object.keys(imported.state.sheets[id].cells)).toEqual(["0,0", "1,0"]);
    for (const key of ["0,0", "1,0"]) expect(imported.state.sheets[id].cells[key].richText).toEqual([{text: "ab", font: {underline: true}}, {text: "cd"}]);
  }
  expect(imported.warnings).toEqual([
    {code: "rich-text", sheetName: "Rich", message: underlineWarning},
    {code: "rich-text", sheetName: "Other", message: underlineWarning},
  ]);
});
it("drops spill cached runs before emitting any rich-text diagnostics", async () => {
  const decoded = decodeXlsxCoreWorkbook(fixture('<r><rPr><u val="double"/><shadow/></rPr><t>ab</t></r><r><t>cd</t></r>', null, {secondCell: true}));
  const sheet = decoded.workbook.sheets[0];
  const workbook = {...decoded.workbook, sheets: [{...sheet, cells: [
    {row: 0, col: 0, formula: {kind: "dynamic-array" as const, expression: '"abcd"', reference: "A1:A2"}, value: sheet.cells[0].value}, sheet.cells[1],
  ]}]};
  const imported = mapDecodedXlsxWorkbook({...decoded, workbook});
  expect(Object.keys(imported.state.sheets["sheet-1"].cells)).toEqual(["0,0", "1,0"]);
  expect(imported.state.sheets["sheet-1"].cells["0,0"].richText).toBeUndefined();
  expect(imported.state.sheets["sheet-1"].cells["1,0"]).toEqual({input: "", value: "abcd", spill: {kind: "child", anchor: {row: 0, col: 0}}});
  expect(imported.warnings.filter(warning => warning.code === "rich-text")).toEqual([]);
  const authored = await new RuntimeWorkbookXlsxAdapter({}).import(await writeOoxmlArchive(encodeXlsxCoreWorkbook({
    ...workbook, sheets: [{...workbook.sheets[0], cells: [
      {...workbook.sheets[0].cells[0], value: {kind: "string", value: "abcd"}}, workbook.sheets[0].cells[1],
    ]}],
  })));
  expect(authored.document.sheets["sheet-1"].cells).toEqual([
    {row: 0, col: 0, data: {content: {kind: "formula", formula: '=\"abcd\"'}}},
    {row: 1, col: 0, data: {content: {kind: "literal", input: "", value: null}}},
  ]);
  expect(authored.diagnostics.filter(warning => warning.code === "rich-text")).toEqual([]);
});
it("drops supported pivot cached runs before emitting any rich-text diagnostics", async () => {
  const {createPivotTableImportFixture} = await import("../../external-tests/xlsx-pivot-import-fixture");
  const parts = new Map(createPivotTableImportFixture().parts);
  const xml = new TextDecoder().decode(parts.get("xl/sharedStrings.xml"));
  parts.set("xl/sharedStrings.xml", new TextEncoder().encode(xml.replace('<t xml:space="preserve">Sales Pivot</t>', '<r><rPr><u val="double"/><shadow/></rPr><t>Sales Pivot</t></r>')));
  const imported = mapDecodedXlsxWorkbook(decodeXlsxCoreWorkbook(createOoxmlPackage(parts)));
  expect(Object.keys(imported.state.pivotTables ?? {})).toEqual(["xlsx-pivot-table-2-1"]);
  expect(imported.state.sheets["sheet-2"].cells).toEqual({});
  const authored = await new RuntimeWorkbookXlsxAdapter({}).import(await writeOoxmlArchive(createOoxmlPackage(parts)));
  expect(authored.document.sheets["sheet-2"].cells).toEqual([]);
  expect(authored.diagnostics.filter(warning => warning.code === "rich-text")).toEqual([]);
  expect(imported.warnings.filter(warning => warning.code === "rich-text")).toEqual([]);
});


it.each([
  ["E1 leading bare run", '<r><t>aaa</t></r><r><rPr><b/></rPr><t>bbb</t></r>', [
    {text: "aaa"}, {text: "bbb", font: {bold: true, italic: false, fontFamily: "Calibri", fontSize: 11}},
  ]],
  ["E2 bare-bold-bare", '<r><t>aaa</t></r><r><rPr><b/></rPr><t>bbb</t></r><r><t>ccc</t></r>', [
    {text: "aaa"}, {text: "bbb", font: {bold: true, italic: false, fontFamily: "Calibri", fontSize: 11}},
    {text: "ccc", font: {italic: false, fontFamily: "Calibri", fontSize: 11}},
  ]],
  ["E2 bold-bare", '<r><rPr><b/></rPr><t>aaa</t></r><r><t>bbb</t></r>', [
    {text: "aaa", font: {bold: true, italic: false, fontFamily: "Calibri", fontSize: 11}},
    {text: "bbb", font: {italic: false, fontFamily: "Calibri", fontSize: 11}},
  ]],
  ["E3 bare-empty-bare", '<r><t>aaa</t></r><r><rPr/><t>bbb</t></r><r><t>ccc</t></r>', undefined],
  ["E1 leading empty rPr", '<r><rPr/><t>aaa</t></r><r><rPr><b/></rPr><t>bbb</t></r>', [
    {text: "aaa"}, {text: "bbb", font: {bold: true, italic: false, fontFamily: "Calibri", fontSize: 11}},
  ]],
  ["empty rPr after formatting", '<r><rPr><b/></rPr><t>aaa</t></r><r><rPr/><t>bbb</t></r>', [
    {text: "aaa", font: {bold: true, italic: false, fontFamily: "Calibri", fontSize: 11}},
    {text: "bbb", font: {italic: false, fontFamily: "Calibri", fontSize: 11}},
  ]],
] as const)("imports Excel run positions: %s", (_name, xml, expected) => {
  const imported = mapped(xml, {family: "Arial", size: 16, italic: true, color: black});
  expect(Object.keys(imported.state.sheets)).toEqual(["sheet-1"]);
  expect(Object.keys(imported.state.sheets["sheet-1"].cells)).toEqual(["0,0"]);
  expect(imported.state.sheets["sheet-1"].cells["0,0"].richText).toEqual(expected);
  expect(imported.warnings).toEqual([]);
});
it("exports leading bare runs and restores the cell font after formatting", async () => {
  const {xml, imported} = await exportRuns([{text: "a"}, {text: "bc", font: {bold: true}}, {text: "d"}],
    {fontFamily: "Arial", fontSize: 16, italic: true});
  expect(xml).toContain('<si><r><t xml:space="preserve">a</t></r><r><rPr><b/><i/><sz val="16"/><color rgb="FF000000"/><rFont val="Arial"/></rPr><t xml:space="preserve">bc</t></r><r><rPr><i/><sz val="16"/><color rgb="FF000000"/><rFont val="Arial"/></rPr><t xml:space="preserve">d</t></r></si>');
  expect(imported.document.sheets["sheet-1"].cells).toHaveLength(1);
  expect(imported.document.sheets["sheet-1"].cells[0].data.content).toEqual({kind: "literal", input: "abcd", value: "abcd", source: {kind: "text"},
    runs: [{text: "a"}, {text: "bc", font: {bold: true}}, {text: "d"}]});
  expect(imported.diagnostics.filter(warning => warning.code === "rich-text")).toEqual([]);
});
it("round-trips leading and trailing fontless runs with no cell font", async () => {
  const {xml, imported} = await exportRuns([{text: "a"}, {text: "bc", font: {bold: true}}, {text: "d"}]);
  expect(xml).toContain('<r><rPr><sz val="11"/><color rgb="FF000000"/><rFont val="Calibri"/></rPr><t xml:space="preserve">d</t></r>');
  expect(imported.document.sheets["sheet-1"].cells).toHaveLength(1);
  expect(imported.document.sheets["sheet-1"].cells[0].data.content).toEqual({kind: "literal", input: "abcd", value: "abcd", source: {kind: "text"},
    runs: [{text: "a"}, {text: "bc", font: {bold: true}}, {text: "d"}]});
  expect(imported.diagnostics.filter(warning => warning.code === "rich-text")).toEqual([]);
});
it("dedupes completed exported runs while distinguishing trailing cell fonts", () => {
  const native = [{text: "a"}, {text: "bc", font: {fontFamily: "Courier New"}}, {text: "d"}];
  const first = exportCellTextRuns(native, {family: "Arial", size: 16, italic: true}, black);
  const second = exportCellTextRuns(native, {family: "Calibri", size: 16, italic: true}, black);
  expect(first).toEqual([
    {text: "a"}, {text: "bc", font: {bold: false, italic: true, underline: "none", strikethrough: false, size: 16, family: "Courier New", color: black}},
    {text: "d", font: {bold: false, italic: true, underline: "none", strikethrough: false, size: 16, family: "Arial", color: black}},
  ]);
  const pkg = encodeXlsxCoreWorkbook({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true, styles: [{}], sheets: [
    {name: "Rich", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0, rows: [], columns: [], merges: [],
      cells: [first, first, second].map((runs, row) => ({row, col: 0, value: {kind: "string", value: "abcd", runs}}))},
  ]});
  expect(new TextDecoder().decode(pkg.parts.get("xl/sharedStrings.xml"))).toContain('count="3" uniqueCount="2"');
  expect([...new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml")).matchAll(/<v>(\d+)<\/v>/g)].map(match => match[1])).toEqual(["0", "0", "1"]);
  const decoded = decodeXlsxCoreWorkbook(pkg);
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0].cells).toHaveLength(3);
  expect(decoded.workbook.sheets[0].cells[2].value).toEqual({kind: "string", value: "abcd", runs: [
    {text: "a"}, {text: "bc", font: {italic: true, size: 16, family: "Courier New", color: black}},
    {text: "d", font: {italic: true, size: 16, family: "Calibri", color: black}},
  ]});
});
