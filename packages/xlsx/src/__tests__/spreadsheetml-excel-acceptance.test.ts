import {createOoxmlPackage} from "@msheet/ooxml";
import {expect, it} from "vitest";
import {decodeXlsxCoreWorkbook, encodeXlsxCoreWorkbook, type XlsxCoreWorkbookRecord} from "../index";
import {assertRootNamespaces} from "./fixtures/root-namespaces";

const excelMetadata = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>`;

// Attribute order and whitespace between tags have no XML meaning.
function canonical(xml: string): string {
  return xml.trim().replace(/>\s+</g, "><").replace(/<([\w:]+)((?:\s+[\w:]+="[^"]*")*)\s*(\/?)>/g,
    (_all, name: string, attrs: string, slash: string) =>
      `<${name}${(attrs.match(/[\w:]+="[^"]*"/g) ?? []).sort().map(attr => ` ${attr}`).join("")}${slash}>`);
}
function workbook(): XlsxCoreWorkbookRecord {
  return {dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true, styles: [{}], sheets: [{
    name: "Sheet1", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
    columns: [], rows: [], merges: [], cells: [{row: 0, col: 0,
      formula: {kind: "dynamic-array", expression: "SEQUENCE(2)", reference: "A1:A2"}, value: {kind: "number", value: 1}},
      {row: 1, col: 0, value: {kind: "number", value: 2}}],
  }]};
}
it("declares workbook relationship namespaces at the root and none on sheets", () => {
  const pkg = encodeXlsxCoreWorkbook(workbook());
  expect([...pkg.parts.keys()].sort()).toEqual([
    "[Content_Types].xml", "_rels/.rels", "xl/_rels/workbook.xml.rels", "xl/metadata.xml",
    "xl/styles.xml", "xl/theme/theme1.xml", "xl/workbook.xml", "xl/worksheets/sheet1.xml",
  ]);
  const xml = new TextDecoder().decode(pkg.parts.get("xl/workbook.xml"));
  expect(xml).toContain('<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">');
  expect(xml.match(/<sheet\b[^>]*>/g)).toEqual(['<sheet name="Sheet1" sheetId="1" r:id="rId1"/>']);
  assertRootNamespaces(pkg);
});
it("writes the canonical Excel dynamic array metadata form", () => {
  const pkg = encodeXlsxCoreWorkbook(workbook());
  expect(canonical(new TextDecoder().decode(pkg.parts.get("xl/metadata.xml")))).toBe(canonical(excelMetadata));
});
it.each(["Excel", "older msheet"])("reads dynamic array metadata in %s form", form => {
  const pkg = encodeXlsxCoreWorkbook(workbook()), parts = new Map(pkg.parts);
  const xml = form === "Excel" ? excelMetadata : excelMetadata
    .replace(' xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"', "")
    .replace(/xda:dynamicArrayProperties/, 'dynamicArrayProperties xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"')
    .replace("{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}", "{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}")
    .replace('pasteValues="1"', 'pasteFormulas="1" pasteValues="1" pasteFormats="1" splitAll="1" clearAll="1" clearContents="1"');
  parts.set("xl/metadata.xml", new TextEncoder().encode(xml));
  const decoded = decodeXlsxCoreWorkbook(createOoxmlPackage(parts));
  expect(decoded.warnings).toEqual([]);
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0].cells).toEqual([
    {row: 0, col: 0, formula: {kind: "dynamic-array", expression: "SEQUENCE(2)", reference: "A1:A2"}, value: {kind: "number", value: 1}},
    {row: 1, col: 0, value: {kind: "number", value: 2}},
  ]);
});
it("keeps incoming non-classic error cells format-native", () => {
  const source = workbook();
  const decoded = decodeXlsxCoreWorkbook(encodeXlsxCoreWorkbook({...source, sheets: [{...source.sheets[0], cells: [
    {row: 0, col: 0, value: {kind: "error", value: "#SPILL!"}},
    {row: 1, col: 0, value: {kind: "error", value: "#FIELD!"}},
  ]}]}));
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0].cells).toEqual([
    {row: 0, col: 0, value: {kind: "error", value: "#SPILL!"}},
    {row: 1, col: 0, value: {kind: "error", value: "#FIELD!"}},
  ]);
  expect(decoded.warnings).toEqual([]);
});

it("writes inline literal strings independently of shared strings and normalizes them on read", () => {
  const source = workbook();
  const pkg = encodeXlsxCoreWorkbook({...source, sheets: [{...source.sheets[0], cells: [
    {row: 0, col: 0, value: {kind: "string", value: "  inline & text  "}, stringStorage: "inline"},
    {row: 1, col: 0, value: {kind: "string", value: ""}, stringStorage: "inline"},
  ]}]});
  expect([...pkg.parts.keys()].sort()).toEqual([
    "[Content_Types].xml", "_rels/.rels", "xl/_rels/workbook.xml.rels", "xl/styles.xml", "xl/theme/theme1.xml", "xl/workbook.xml", "xl/worksheets/sheet1.xml",
  ]);
  const xml = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));
  expect(xml).toContain('<c r="A1" t="inlineStr"><is><t xml:space="preserve">  inline &amp; text  </t></is></c>');
  expect(xml).toContain('<c r="A2" t="inlineStr"><is><t xml:space="preserve"></t></is></c>');
  const decoded = decodeXlsxCoreWorkbook(pkg);
  expect(decoded.warnings).toEqual([]);
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0].cells).toEqual([
    {row: 0, col: 0, value: {kind: "string", value: "  inline & text  "}},
    {row: 1, col: 0, value: {kind: "string", value: ""}},
  ]);
  assertRootNamespaces(pkg);
});
