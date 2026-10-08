import {expect, it} from "vitest";
import {createOoxmlPackage} from "@msheet/ooxml";
import {encodeXlsxCoreWorkbook, decodeXlsxCoreWorkbook, type XlsxCoreWorkbookRecord} from "../index";

function fixture(): XlsxCoreWorkbookRecord {
  const range = {start: {row: 2, col: 3}, end: {row: 5, col: 4}};
  return {dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true, styles: [{}],
    sheets: [{name: "Data", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      cells: [], rows: [], columns: [], merges: [], tables: [{id: 1, name: "Sales", range,
        hasHeaders: true, showTotals: false, showFilterButtons: false,
        autoFilter: {range, columns: [{col: 3, criterion: {kind: "values", values: ["East"], includeBlank: false}}],
          sort: {kind: "value", col: 4, order: "desc"}},
        columns: [{id: 1, name: "Region"}, {id: 2, name: "Amount"}],
        style: {name: "TableStyleMedium2", firstColumn: false, lastColumn: false, bandedRows: true, bandedColumns: false}}]}]};
}

it("retains active predicates and sort while hiding every table filter button", () => {
  const source = fixture(), archive = encodeXlsxCoreWorkbook(source);
  const xml = new TextDecoder().decode(archive.parts.get("xl/tables/table1.xml"));
  expect(xml).toContain('<filterColumn colId="0" hiddenButton="1">');
  expect(xml).toContain('<filterColumn colId="1" hiddenButton="1"');
  const decoded = decodeXlsxCoreWorkbook(archive);
  expect(decoded.warnings).toEqual([]);
  expect(decoded.workbook.sheets[0].tables?.[0]).toEqual(source.sheets[0].tables?.[0]);
});

it("keeps the normalization warning for mixed per-column button visibility", () => {
  const archive = encodeXlsxCoreWorkbook(fixture()), path = "xl/tables/table1.xml";
  const xml = new TextDecoder().decode(archive.parts.get(path));
  const changed = xml.replace('colId="1" hiddenButton="1"', 'colId="1"');
  expect(changed).not.toBe(xml);
  const decoded = decodeXlsxCoreWorkbook(createOoxmlPackage([...archive.parts].map(([name, data]) =>
    [name, name === path ? new TextEncoder().encode(changed) : data])));
  expect(decoded.workbook.sheets[0].tables?.[0].showFilterButtons).toBe(true);
  expect(decoded.workbook.sheets[0].tables?.[0].autoFilter).toEqual(fixture().sheets[0].tables?.[0].autoFilter);
  expect(decoded.warnings).toContainEqual({code: "tables-and-filters", sheetName: "Data", message: "Per-column filter-button visibility was normalized."});
});
