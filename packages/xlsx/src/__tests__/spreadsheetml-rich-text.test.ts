import {expect, it} from "vitest";
import {createOoxmlPackage} from "@msheet/ooxml";
import {decodeXlsxCoreWorkbook, encodeXlsxCoreWorkbook, type XlsxCoreCellRecord, type XlsxCoreTextRun, type XlsxCoreWorkbookRecord} from "../index";

function workbook(cells: readonly XlsxCoreCellRecord[]): XlsxCoreWorkbookRecord {
  return {dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true, styles: [{}], sheets: [
    {name: "Rich", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0, rows: [], columns: [], merges: [], cells},
  ]};
}
function readText(xml: string, inline = false, styles?: string) {
  const parts = new Map(encodeXlsxCoreWorkbook(workbook([{row: 0, col: 0, ...(inline ? {stringStorage: "inline" as const} : {}), value: {kind: "string", value: "seed"}}])).parts);
  if (inline) {
    const sheet = new TextDecoder().decode(parts.get("xl/worksheets/sheet1.xml"));
    parts.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(sheet.replace(/<is>.*?<\/is>/, `<is>${xml}</is>`)));
  } else parts.set("xl/sharedStrings.xml", new TextEncoder().encode(`<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si>${xml}</si></sst>`));
  if (styles) parts.set("xl/styles.xml", new TextEncoder().encode(styles));
  return decodeXlsxCoreWorkbook(createOoxmlPackage(parts));
}
const text = '<r><rPr><b/><sz val="14"/><color rgb="FFFF0000"/><rFont val="Arial"/><family val="2"/><vertAlign val="superscript"/></rPr><t>ab</t></r><r><t xml:space="preserve"> cd</t></r>';

it.each([false, true])("reads raw shared/inline runs with immediate colours (inline=%s)", inline => {
  const decoded = readText(text, inline);
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0].cells).toEqual([{row: 0, col: 0, value: {kind: "string", value: "ab cd", runs: [
    {text: "ab", font: {bold: true, size: 14, color: "#ff0000", family: "Arial", vertAlign: "superscript"}}, {text: " cd"},
  ]}}]);
  const value = decoded.workbook.sheets[0].cells[0].value;
  if (value?.kind !== "string") throw Error("Expected text");
  expect(value.runs?.map(run => run.text).join("")).toBe("ab cd");
  expect(decoded.workbook.defaultFont).toEqual({size: 11, color: "#000000", family: "Calibri"});
  expect(decoded.warnings).toEqual([]);
});
it("keeps empty rPr, explicit off and variants, ignores phonetics and malformed properties", () => {
  const decoded = readText('<t>pre</t><r><rPr/></r><r><rPr/></r><r><rPr/><t>a</t></r><rPh><t>phonetic</t></rPh><r><rPr><b val="0"/><i val="false"/><u val="double"/><shadow/></rPr><t>b</t></r><r><rPr><u/></rPr><t>c</t></r><r><rPr><sz val="abc"/><b/><u val="bad"/><vertAlign val="bad"/><color rgb="no"/></rPr><t>d</t></r><r><rPr><sz val="0"/><color theme="bad"/></rPr><t>e</t></r><t>post</t>');
  expect(decoded.workbook.sheets[0].cells).toEqual([{row: 0, col: 0, value: {kind: "string", value: "preabcdepost", runs: [
    {text: "pre"}, {text: "a", font: {}}, {text: "b", font: {bold: false, italic: false, underline: "double", shadow: true}},
    {text: "c", font: {underline: "single"}}, {text: "d", font: {bold: true}}, {text: "e", font: {}}, {text: "post"},
  ]}}]);
  expect(readText('<r><t/></r><rPh><t>ignored</t></rPh>').workbook.sheets[0].cells[0].value).toEqual({kind: "string", value: ""});
});
it("resolves run theme tint and custom indexed colours like cell fonts", () => {
  const base = encodeXlsxCoreWorkbook({...workbook([{row: 0, col: 0, value: {kind: "string", value: "seed"}}]), styles: [{},
    {font: {color: {kind: "theme", slot: "accent1", tint: 0.25}}}, {font: {color: "#123456"}}]});
  const parts = new Map(base.parts);
  const styles = new TextDecoder().decode(parts.get("xl/styles.xml"));
  parts.set("xl/styles.xml", new TextEncoder().encode(styles.replace('rgb="FF123456"', 'indexed="0"').replace('</styleSheet>', '<colors><indexedColors><rgbColor rgb="FF123456"/></indexedColors></colors></styleSheet>')));
  parts.set("xl/sharedStrings.xml", new TextEncoder().encode('<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><r><rPr><color theme="4" tint="0.25"/></rPr><t>a</t></r><r><rPr><color indexed="0"/></rPr><t>b</t></r></si></sst>'));
  const decoded = decodeXlsxCoreWorkbook(createOoxmlPackage(parts));
  expect(decoded.workbook.styles).toHaveLength(3);
  expect(decoded.workbook.styles[1].font?.color).toEqual({kind: "theme", slot: "accent1", tint: 0.25});
  expect(decoded.workbook.styles[2].font?.color).toBe("#123456");
  expect(decoded.workbook.sheets[0].cells[0].value).toEqual({kind: "string", value: "ab", runs: [
    {text: "a", font: {color: {kind: "theme", slot: "accent1", tint: 0.25}}}, {text: "b", font: {color: "#123456"}},
  ]});
});
const runsA: readonly XlsxCoreTextRun[] = [{text: "a", font: {bold: true, size: 14, color: "#ff0000", family: "Arial", vertAlign: "superscript"}}, {text: "b"}];
it("writes exact runs, dedupes full stable records and resolves every shared index", () => {
  const cells: XlsxCoreCellRecord[] = [undefined, runsA, runsA, [{text: "ab", font: {italic: true}}]].map((runs, row) => ({row, col: 0, value: {kind: "string", value: "ab", ...(runs ? {runs} : {})}}));
  const pkg = encodeXlsxCoreWorkbook(workbook(cells));
  const xml = new TextDecoder().decode(pkg.parts.get("xl/sharedStrings.xml"));
  expect(xml).toContain('<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="4" uniqueCount="3">');
  expect(xml).toContain('<si><r><rPr><b/><vertAlign val="superscript"/><sz val="14"/><color rgb="FFFF0000"/><rFont val="Arial"/></rPr><t xml:space="preserve">a</t></r><r><t xml:space="preserve">b</t></r></si>');
  const sheet = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));
  expect([...sheet.matchAll(/<v>(\d+)<\/v>/g)].map(match => match[1])).toEqual(["0", "1", "1", "2"]);
  expect(decodeXlsxCoreWorkbook(pkg).workbook.sheets[0].cells).toEqual(cells);
  const reordered = [{text: "ab", font: {color: {kind: "theme" as const, slot: "accent1" as const, tint: 0.2}, bold: true}},
    {text: "ab", font: {bold: true, color: {tint: 0.2, slot: "accent1" as const, kind: "theme" as const}}}];
  const stable = encodeXlsxCoreWorkbook(workbook(reordered.map((run, row) => ({row, col: 0, value: {kind: "string", value: "ab", runs: [run]}}))));
  expect(new TextDecoder().decode(stable.parts.get("xl/sharedStrings.xml"))).toContain('count="2" uniqueCount="1"');
});
it("writes inline rich strings and raw runs round-trip", () => {
  const cells: XlsxCoreCellRecord[] = [{row: 0, col: 0, stringStorage: "inline", value: {kind: "string", value: "ab", runs: runsA}}];
  const pkg = encodeXlsxCoreWorkbook(workbook(cells));
  expect(new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"))).toContain('<is><r><rPr><b/>');
  expect(decodeXlsxCoreWorkbook(pkg).workbook.sheets[0].cells).toEqual([{row: 0, col: 0, value: {kind: "string", value: "ab", runs: runsA}}]);
});
it.each([
  {formula: {kind: "ordinary", expression: '"ab"'}, value: {kind: "string", value: "ab", runs: runsA}},
  {value: {kind: "number", value: 1, runs: runsA}},
  {value: {kind: "string", value: "", runs: [{text: ""}]}},
  {value: {kind: "string", value: "ab", runs: [{text: "ac"}]}},
  {value: {kind: "string", value: "\u0001", runs: [{text: "\u0002"}]}},
  ...[NaN, Infinity, 0, -1].map(size => ({value: {kind: "string", value: "ab", runs: [{text: "ab", font: {size}}]}})),
])("rejects invalid rich strings with invalid-file: %j", cell => {
  expect(() => encodeXlsxCoreWorkbook(workbook([{row: 0, col: 0, ...cell} as XlsxCoreCellRecord]))).toThrowError(expect.objectContaining({code: "invalid-file"}));
});
it("writes all run-font children in order and retains empty rPr", () => {
  const pkg = encodeXlsxCoreWorkbook(workbook([{row: 0, col: 0, value: {kind: "string", value: "abc", runs: [
    {text: "a", font: {bold: true, italic: true, strikethrough: true, underline: "doubleAccounting", vertAlign: "subscript", size: 12, color: "#123456", family: "Arial", outline: true, shadow: true, condense: true, extend: true}},
    {text: "b", font: {}}, {text: "c", font: {bold: false, underline: "none", vertAlign: "baseline"}},
  ]}}]));
  expect(new TextDecoder().decode(pkg.parts.get("xl/sharedStrings.xml"))).toContain('<si><r><rPr><b/><i/><strike/><u val="doubleAccounting"/><vertAlign val="subscript"/><sz val="12"/><color rgb="FF123456"/><rFont val="Arial"/><outline/><shadow/><condense/><extend/></rPr><t xml:space="preserve">a</t></r><r><rPr/><t xml:space="preserve">b</t></r><r><rPr/><t xml:space="preserve">c</t></r></si>');
  expect(decodeXlsxCoreWorkbook(pkg).workbook.sheets[0].cells[0].value).toEqual({kind: "string", value: "abc", runs: [
    {text: "a", font: {bold: true, italic: true, strikethrough: true, underline: "doubleAccounting", vertAlign: "subscript", size: 12, color: "#123456", family: "Arial", outline: true, shadow: true, condense: true, extend: true}},
    {text: "b", font: {}}, {text: "c", font: {}},
  ]});
});

it.each([false, true])("ignores foreign and nested string elements without ending capture (inline=%s)", inline => {
  const container = inline ? "is" : "si";
  const decoded = readText(`<r><rPr><x:${container} xmlns:x="urn:ignored"/><${container}/><b/></rPr><t>a</t></r><x:r xmlns:x="urn:ignored"><t>ignored</t></x:r><r><x:rPr xmlns:x="urn:ignored"><b/></x:rPr><x:t xmlns:x="urn:ignored">ignored</x:t><t>b</t></r>`, inline);
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0].cells).toEqual([{row: 0, col: 0, value: {kind: "string", value: "ab", runs: [
    {text: "a", font: {bold: true}}, {text: "b"},
  ]}}]);
});
it("parses padded run RGB exactly like cell-font RGB", () => {
  const parts = new Map(encodeXlsxCoreWorkbook({...workbook([{row: 0, col: 0, styleIndex: 1, value: {kind: "string", value: "ab"}}]), styles: [{}, {font: {color: "#ff0000"}}]}).parts);
  parts.set("xl/styles.xml", new TextEncoder().encode(new TextDecoder().decode(parts.get("xl/styles.xml")).replace('rgb="FFFF0000"', 'rgb=" FFFF0000 "')));
  parts.set("xl/sharedStrings.xml", new TextEncoder().encode('<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><r><rPr><color rgb=" FFFF0000 "/></rPr><t>a</t></r><r><t>b</t></r></si></sst>'));
  const decoded = decodeXlsxCoreWorkbook(createOoxmlPackage(parts));
  expect(decoded.workbook.styles).toHaveLength(2);
  expect(decoded.workbook.styles[1].font?.color).toBe("#ff0000");
  expect(decoded.workbook.sheets[0].cells).toEqual([{row: 0, col: 0, styleIndex: 1, value: {kind: "string", value: "ab", runs: [{text: "a", font: {color: "#ff0000"}}, {text: "b"}]}}]);
});
it.each([
  ["bold", {bold: true}, {}], ["italic", {italic: true}, {}],
  ["strike", {strikethrough: true}, {}], ["underline", {underline: "single"}, {underline: "double"}],
  ["size", {size: 12}, {size: 14}], ["family", {family: "Arial"}, {family: "Calibri"}],
  ["colour", {color: "#ff0000"}, {color: "#0000ff"}],
  ["vertAlign", {vertAlign: "superscript"}, {vertAlign: "subscript"}],
  ["outline", {outline: true}, {}], ["shadow", {shadow: true}, {}],
  ["condense", {condense: true}, {}], ["extend", {extend: true}, {}],
] as const)("dedupe distinguishes fonts differing only in %s and decodes each index", (_key, first, second) => {
  const cells: XlsxCoreCellRecord[] = [first, second].map((font, row) => ({row, col: 0, value: {kind: "string", value: "ab", runs: [{text: "a", font}, {text: "b"}]}}));
  const pkg = encodeXlsxCoreWorkbook(workbook(cells));
  expect(new TextDecoder().decode(pkg.parts.get("xl/sharedStrings.xml"))).toContain('count="2" uniqueCount="2"');
  expect([...new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml")).matchAll(/<v>(\d+)<\/v>/g)].map(match => match[1])).toEqual(["0", "1"]);
  expect(decodeXlsxCoreWorkbook(pkg).workbook.sheets[0].cells).toEqual(cells);
});
it.each([
  {value: {kind: "string", value: "ab", runs: [{text: "ac"}]}},
  {value: {kind: "string", value: "", runs: [{text: ""}]}},
  ...[NaN, Infinity, 0, -1].map(size => ({value: {kind: "string", value: "ab", runs: [{text: "ab", font: {size}}]}})),
])("rejects invalid inline runs with invalid-file: %j", cell => {
  expect(() => encodeXlsxCoreWorkbook(workbook([{row: 0, col: 0, stringStorage: "inline", ...cell} as XlsxCoreCellRecord])))
    .toThrowError(expect.objectContaining({code: "invalid-file"}));
});
