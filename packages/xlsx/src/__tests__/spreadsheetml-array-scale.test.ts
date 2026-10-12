import {createOoxmlPackage, tokenizeXml} from "@msheet/ooxml";
import {expect, it} from "vitest";
import {decodeXlsxCoreWorkbook, encodeXlsxCoreWorkbook, type XlsxCoreCellRecord, type XlsxCoreWorkbookRecord} from "../index";

function workbook(cells: XlsxCoreCellRecord[]): XlsxCoreWorkbookRecord {
  return {dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
    styles: [{}], sheets: [{name: "Arrays", visibility: "visible", showGridlines: true,
      frozenRows: 0, frozenColumns: 0, columns: [], rows: [], merges: [], cells}]};
}

const columns = ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J"];
function oneCellArrays(count: number): XlsxCoreCellRecord[] {
  return Array.from({length: count}, (_, index) => ({row: Math.floor(index / 10), col: index % 10,
    formula: {kind: "dynamic-array", expression: "1", reference: `${columns[index % 10]}${Math.floor(index / 10) + 1}`}}));
}

function worksheetFixture(xml: string) {
  const base = encodeXlsxCoreWorkbook(workbook([{row: 0, col: 0,
    formula: {kind: "dynamic-array", expression: "1", reference: "A1"}}]));
  const parts = new Map(base.parts);
  parts.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(xml));
  return createOoxmlPackage(parts);
}

it("reader accepts 110000 one-cell dynamic arrays below the XML token limit", () => {
  const rows: string[] = [];
  for (let row = 1; row <= 11000; row++) {
    rows.push(`<row r="${row}">${columns.map(col => {
      const reference = `${col}${row}`;
      return `<c r="${reference}" cm="1"><f t="array" ref="${reference}">1</f></c>`;
    }).join("")}</row>`);
  }
  const xml = '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
    + rows.join("") + '</sheetData></worksheet>';
  let tokenCount = 0;
  for (const _token of tokenizeXml(xml)) tokenCount++;
  expect(tokenCount).toBe(572004);
  expect(tokenCount).toBeLessThan(1_000_000);
  const decoded = decodeXlsxCoreWorkbook(worksheetFixture(xml));
  expect(decoded.warnings).toEqual([]);
  expect(decoded.workbook.sheets).toHaveLength(1);
  const cells = decoded.workbook.sheets[0].cells;
  expect(cells).toHaveLength(110000);
  expect(cells.filter(cell => cell.formula?.kind === "dynamic-array")).toHaveLength(110000);
  expect(cells[0]).toEqual({row: 0, col: 0, formula: {kind: "dynamic-array", expression: "1", reference: "A1"}});
  expect(cells[109999]).toEqual({row: 10999, col: 9, formula: {kind: "dynamic-array", expression: "1", reference: "J11000"}});
}, 20000);

it("reader rejects a single array projecting more than 100000 cells beyond its anchor", () => {
  const pkg = worksheetFixture('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    + '<sheetData><row r="1"><c r="A1" cm="1"><f t="array" ref="A1:A100002">1</f></c></row></sheetData></worksheet>');
  expect(() => decodeXlsxCoreWorkbook(pkg)).toThrowError(expect.objectContaining({
    code: "file-too-large", message: "Array formula ranges exceed the supported projected-cell limit.",
  }));
});

it("reader permits exactly 100000 projected cells beyond the anchor", () => {
  const pkg = worksheetFixture('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    + '<sheetData><row r="1"><c r="A1" cm="1"><f t="array" ref="A1:A100001">1</f></c></row></sheetData></worksheet>');
  const decoded = decodeXlsxCoreWorkbook(pkg);
  expect(decoded.warnings).toEqual([]);
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0].cells).toEqual([{row: 0, col: 0,
    formula: {kind: "dynamic-array", expression: "1", reference: "A1:A100001"}}]);
});

it("writer serialises 150000 one-cell arrays within 5 seconds", () => {
  const source = workbook(oneCellArrays(150000));
  const started = performance.now();
  const pkg = encodeXlsxCoreWorkbook(source);
  const elapsed = performance.now() - started;
  expect(elapsed).toBeLessThan(5000);
  const xml = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));
  expect(xml.match(/<f ref="[^"]+" t="array"/g)).toHaveLength(150000);
  expect(xml.match(/ cm="1"/g)).toHaveLength(150000);
  expect(xml).toContain('<c cm="1" r="A1"><f ref="A1" t="array">1</f></c>');
  expect(xml).toContain('<c cm="1" r="J15000"><f ref="J15000" t="array">1</f></c>');
  expect(pkg.parts.has("xl/metadata.xml")).toBe(true);
}, 10000);

it.each(["array", "dynamic-array"] as const)("writer rejects overlapping 2x2 %s ranges", kind => {
  expect(() => encodeXlsxCoreWorkbook(workbook([
    {row: 0, col: 0, formula: {kind, expression: "1", reference: "A1:B2"}},
    {row: 1, col: 1, formula: {kind, expression: "2", reference: "B2:C3"}},
  ]))).toThrowError("Array formula ranges overlap.");
});

it.each(["array", "dynamic-array"] as const)("writer rejects an ordinary formula inside a %s range regardless of record order", kind => {
  const cells: XlsxCoreCellRecord[] = [
    {row: 1, col: 1, formula: {kind: "ordinary", expression: "2"}},
    {row: 0, col: 0, formula: {kind, expression: "1", reference: "A1:B2"}},
  ];
  for (const ordered of [cells, [...cells].reverse()]) {
    expect(() => encodeXlsxCoreWorkbook(workbook(ordered)))
      .toThrowError("An array formula range contains another formula anchor.");
  }
});
