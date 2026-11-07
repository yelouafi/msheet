import {createOoxmlPackage} from "@msheet/ooxml";
import {expect, it} from "vitest";
import {decodeXlsxCoreWorkbook, encodeXlsxCoreWorkbook, type XlsxCoreWorksheetRecord} from "../index";

function workbook(sheet: Partial<XlsxCoreWorksheetRecord> = {}) {
  return {dateSystem: "1900" as const, calculationMode: "automatic" as const, fullCalculationOnLoad: true,
    styles: [{}, {fillColor: "#ffffff"}], sheets: [{name: "Axes", visibility: "visible" as const, showGridlines: true,
      frozenRows: 0, frozenColumns: 0, columns: [], rows: [], cells: [], merges: [], ...sheet}]};
}
function source(body: string) {
  const pkg = encodeXlsxCoreWorkbook(workbook()), parts = new Map(pkg.parts);
  const xml = new TextDecoder().decode(parts.get("xl/worksheets/sheet1.xml"));
  parts.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(xml.replace("<sheetData/>", body)));
  return createOoxmlPackage(parts);
}

it("retains style-only columns and rows, including style zero", () => {
  const decoded = decodeXlsxCoreWorkbook(source('<cols><col min="1" max="16384" style="1"/></cols><sheetData><row r="5" s="1" customFormat="1"/><row r="6" s="0" customFormat="1"/></sheetData>'));
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0].columns).toEqual([{min: 0, max: 16383, styleIndex: 1}]);
  expect(decoded.workbook.sheets[0].rows).toEqual([{index: 4, styleIndex: 1}, {index: 5, styleIndex: 0}]);
  expect(decoded.workbook.sheets[0].cells).toEqual([]);
  expect(decoded.warnings).toEqual([]);
});
it.each(['customFormat="1"', 'customFormat="0"', ''])("honours row s only with customFormat=1: %s", flag => {
  const decoded = decodeXlsxCoreWorkbook(source(`<sheetData><row r="2" ht="20" s="1" ${flag}/><row r="3" s="1" ${flag}/></sheetData>`));
  expect(decoded.workbook.sheets[0].rows).toEqual(flag === 'customFormat="1"'
    ? [{index: 1, height: 20, styleIndex: 1}, {index: 2, styleIndex: 1}] : [{index: 1, height: 20}]);
});
it("writes axis styles and a styled empty row with customFormat", () => {
  const pkg = encodeXlsxCoreWorkbook(workbook({columns: [{min: 3, max: 16383, styleIndex: 1}], rows: [{index: 4, styleIndex: 1}, {index: 5, styleIndex: 0}]}));
  const xml = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));
  expect(xml).toContain('<col max="16384" min="4" style="1"/>');
  expect(xml).toContain('<row customFormat="1" r="5" s="1"/>');
  expect(xml).toContain('<row customFormat="1" r="6" s="0"/>');
  const decoded = decodeXlsxCoreWorkbook(pkg);
  expect(decoded.workbook.sheets[0].columns).toEqual([{min: 3, max: 16383, styleIndex: 1}]);
  expect(decoded.workbook.sheets[0].rows).toEqual([{index: 4, styleIndex: 1}, {index: 5, styleIndex: 0}]);
});
it.each(['-1', '2', 'NaN'])("rejects invalid axis style indices %s", index => {
  expect(() => decodeXlsxCoreWorkbook(source(`<cols><col min="1" max="1" style="${index}"/></cols><sheetData/>`))).toThrow();
  expect(() => decodeXlsxCoreWorkbook(source(`<sheetData><row r="1" s="${index}" customFormat="1"/></sheetData>`))).toThrow();
  expect(() => encodeXlsxCoreWorkbook(workbook({columns: [{min: 0, max: 0, styleIndex: Number(index)}]}))).toThrow();
  expect(() => encodeXlsxCoreWorkbook(workbook({rows: [{index: 0, styleIndex: Number(index)}]}))).toThrow();
});

it("retains format-neutral empty c records without inventing styles", () => {
  const decoded = decodeXlsxCoreWorkbook(source('<sheetData><row r="6"><c r="A6"/><c r="K6"/></row></sheetData>'));
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0].cells).toEqual([{row: 5, col: 0}, {row: 5, col: 10}]);
  const reloaded = decodeXlsxCoreWorkbook(encodeXlsxCoreWorkbook(decoded.workbook));
  expect(reloaded.workbook.sheets[0].cells).toEqual([{row: 5, col: 0}, {row: 5, col: 10}]);
});
