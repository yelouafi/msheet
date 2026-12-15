import {createOoxmlPackage} from "@msheet/ooxml";
import {expect, it} from "vitest";
import {decodeXlsxCoreWorkbook, encodeXlsxCoreWorkbook, type XlsxCoreWorksheetRecord} from "../index";

function workbook(sheet: Partial<XlsxCoreWorksheetRecord> = {}) {
  return {dateSystem: "1900" as const, calculationMode: "automatic" as const, fullCalculationOnLoad: true,
    styles: [{}], sheets: [{name: "Heights", visibility: "visible" as const, showGridlines: true,
      frozenRows: 0, frozenColumns: 0, columns: [], rows: [], cells: [], merges: [], ...sheet}]};
}

function withFormat(attributes: string) {
  const pkg = encodeXlsxCoreWorkbook(workbook());
  const parts = new Map(pkg.parts);
  const xml = new TextDecoder().decode(parts.get("xl/worksheets/sheet1.xml"));
  parts.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(
    xml.replace("<sheetData", `<sheetFormatPr ${attributes}/><sheetData`)));
  return createOoxmlPackage(parts);
}

it.each([
  ['defaultRowHeight="12.75" customHeight="1" zeroHeight="1"', {defaultRowHeight: 12.75, customHeight: true, zeroHeight: true}],
  ['defaultRowHeight="30" customHeight="0" zeroHeight="0"', {defaultRowHeight: 30, customHeight: false, zeroHeight: false}],
  ['defaultRowHeight="0"', {defaultRowHeight: 0}],
  ['defaultRowHeight="12.75"', {defaultRowHeight: 12.75}],
])("reads sheetFormatPr %s", (attributes, expected) => {
  const decoded = decodeXlsxCoreWorkbook(withFormat(attributes));
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0]).toMatchObject(expected);
  expect(decoded.warnings).toEqual([]);
});

it.each(["-1", "NaN", "Infinity", "text"])("rejects invalid default row height %s", value => {
  expect(() => decodeXlsxCoreWorkbook(withFormat(`defaultRowHeight="${value}"`)))
    .toThrow("A default row height must be a non-negative number.");
  expect(() => encodeXlsxCoreWorkbook(workbook({defaultRowHeight: Number(value)})))
    .toThrow("A default row height must be a non-negative number.");
});

it.each(["customHeight", "zeroHeight"])("validates the sheetFormatPr boolean %s", attribute => {
  expect(() => decodeXlsxCoreWorkbook(withFormat(`defaultRowHeight="12.75" ${attribute}="invalid"`)))
    .toThrow('SpreadsheetML contains an invalid boolean: "invalid".');
});

it.each(['defaultRowHeight="12.75"', ''])("rejects a second sheetFormatPr after %s", firstAttributes => {
  const pkg = withFormat(`${firstAttributes}/><sheetFormatPr defaultRowHeight="30"`);
  expect(() => decodeXlsxCoreWorkbook(pkg))
    .toThrow("A worksheet contains more than one sheetFormatPr element.");
});

it("writes the stored sheet height and flags between sheetViews and cols", () => {
  const pkg = encodeXlsxCoreWorkbook(workbook({defaultRowHeight: 12.75, customHeight: false, zeroHeight: true,
    columns: [{min: 0, max: 0, width: 10}]}));
  const xml = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));
  expect(xml).toContain('</sheetViews><sheetFormatPr customHeight="0" defaultRowHeight="12.75" zeroHeight="1"/><cols>');
  expect(xml).toContain('</cols><sheetData/>');
  const decoded = decodeXlsxCoreWorkbook(pkg);
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0]).toMatchObject({defaultRowHeight: 12.75, customHeight: false, zeroHeight: true});
});

it("omits customHeight when the core record has no flag", () => {
  const pkg = encodeXlsxCoreWorkbook(workbook({defaultRowHeight: 12.75}));
  const xml = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));
  expect(xml).toContain('<sheetFormatPr defaultRowHeight="12.75"/>');
  expect(xml).not.toContain("customHeight");
  const decoded = decodeXlsxCoreWorkbook(pkg);
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0].defaultRowHeight).toBe(12.75);
  expect(decoded.workbook.sheets[0]).not.toHaveProperty("customHeight");
});

it("omits sheetFormatPr when the default height is absent", () => {
  const pkg = encodeXlsxCoreWorkbook(workbook());
  expect(new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"))).not.toContain("sheetFormatPr");
  const decoded = decodeXlsxCoreWorkbook(pkg);
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0]).not.toHaveProperty("defaultRowHeight");
});

it.each([
  {rows: [], height: 173},
  {rows: [{index: 2, height: 30}], height: 196},
  {rows: [{index: 2, height: 30, hidden: true}], height: 156},
])("uses the sheet default and marker offsets for twoCellAnchor extents: $height", ({rows, height}) => {
  const pkg = encodeXlsxCoreWorkbook(workbook({rows, images: [{name: "Logo", zIndex: 0,
    anchor: {row: 0, col: 0, offsetX: 0, offsetY: 2, width: 64, height: 100},
    contentType: "image/png", data: Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])}]}));
  const parts = new Map(pkg.parts);
  const sheet = new TextDecoder().decode(parts.get("xl/worksheets/sheet1.xml"));
  parts.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(sheet.replace("<sheetData", '<sheetFormatPr defaultRowHeight="12.75"/><sheetData')));
  const drawing = new TextDecoder().decode(parts.get("xl/drawings/drawing1.xml"));
  parts.set("xl/drawings/drawing1.xml", new TextEncoder().encode(drawing
    .replace(/oneCellAnchor/g, "twoCellAnchor")
    .replace(/<xdr:ext[^>]*\/>/, '<xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>47625</xdr:rowOff></xdr:to>')));
  const decoded = decodeXlsxCoreWorkbook(createOoxmlPackage(parts));
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0].images).toHaveLength(1);
  expect(decoded.workbook.sheets[0].images![0].anchor).toEqual({row: 0, col: 0, offsetX: 0, offsetY: 2, width: 64, height});
  expect(decoded.warnings).toEqual([]);
});

it("locates an absoluteAnchor at 170px on row 10 of a 12.75pt sheet", () => {
  const pkg = encodeXlsxCoreWorkbook(workbook({defaultRowHeight: 12.75, images: [{name: "Logo", zIndex: 0,
    anchor: {row: 0, col: 0, offsetX: 0, offsetY: 0, width: 64, height: 100},
    contentType: "image/png", data: Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])}]}));
  const parts = new Map(pkg.parts);
  const drawing = new TextDecoder().decode(parts.get("xl/drawings/drawing1.xml"));
  parts.set("xl/drawings/drawing1.xml", new TextEncoder().encode(drawing
    .replace(/oneCellAnchor/g, "absoluteAnchor")
    .replace(/<xdr:from>.*?<\/xdr:from>/, '<xdr:pos x="0" y="1619250"/>')));
  const decoded = decodeXlsxCoreWorkbook(createOoxmlPackage(parts));
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0].images).toHaveLength(1);
  expect(decoded.workbook.sheets[0].images![0].anchor)
    .toEqual({row: 10, col: 0, offsetX: 0, offsetY: 0, width: 64, height: 100});
  expect(decoded.warnings).toEqual([]);
});
