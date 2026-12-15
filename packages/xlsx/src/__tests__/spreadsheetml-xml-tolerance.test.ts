import {expect, it} from "vitest";
import {createOoxmlPackage} from "@msheet/ooxml";
import {decodeXlsxCoreWorkbook, encodeXlsxCoreWorkbook, type XlsxCoreWorkbookRecord} from "../index";

function partsWithValueCharacters() {
  const workbook: XlsxCoreWorkbookRecord = {
    dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true, styles: [{}],
    sheets: [{name: "My Sheet", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      rows: [], columns: [], merges: [], cells: [{row: 0, col: 0, value: {kind: "number", value: 10}}],
      charts: [{name: "Chart", type: "column", zIndex: 1,
        anchor: {row: 3, col: 3, offsetX: 0, offsetY: 0, width: 400, height: 300},
        series: [{valuesSource: {sheetIndex: 0, range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}}}],
        showTitle: false, showLegend: false, showCategoryAxis: true, showValueAxis: true, showGridlines: true}],
    }],
  };
  const parts = new Map(encodeXlsxCoreWorkbook(workbook).parts);
  const sheet = "xl/worksheets/sheet1.xml";
  parts.set(sheet, new TextEncoder().encode(new TextDecoder().decode(parts.get(sheet)).replace('</sheetData>', '<row r="2"><c r="A2" t="inlineStr"><is><t>a\u0002&#2;<![CDATA[b\u0002]]></t></is></c></row></sheetData>')));
  const drawing = "xl/drawings/drawing1.xml";
  parts.set(drawing, new TextEncoder().encode(new TextDecoder().decode(parts.get(drawing)).replace('name="Chart"', 'name="Ch\u0002art"')));
  return parts;
}

it("reports one warning per affected part across repeated feature scans, with sheet names", () => {
  const decoded = decodeXlsxCoreWorkbook(createOoxmlPackage(partsWithValueCharacters()));
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0].cells).toHaveLength(2);
  expect(decoded.workbook.sheets[0].cells[1]).toMatchObject({row: 1, col: 0, value: {kind: "string", value: "a\uFFFD\uFFFDb\uFFFD"}});
  expect(decoded.workbook.sheets[0].charts).toHaveLength(1);
  expect(decoded.workbook.sheets[0].charts?.[0].name).toBe("Ch\uFFFDart");
  expect(decoded.warnings).toEqual([
    {code: "unsupported-content", sheetName: "My Sheet", message: 'Replaced 1 forbidden XML character(s) in "xl/drawings/drawing1.xml" with U+FFFD.'},
    {code: "unsupported-content", sheetName: "My Sheet", message: 'Replaced 3 forbidden XML character(s) in "xl/worksheets/sheet1.xml" with U+FFFD.'},
  ]);
});

it.each(["[Content_Types].xml", "xl/worksheets/_rels/sheet1.xml.rels"])("keeps forbidden values fatal in package metadata %s", part => {
  const parts = partsWithValueCharacters();
  const xml = new TextDecoder().decode(parts.get(part));
  parts.set(part, new TextEncoder().encode(xml.replace('Type="', 'Type="\u0002')));
  expect(() => decodeXlsxCoreWorkbook(createOoxmlPackage(parts))).toThrowError("The XML part contains a forbidden character.");
});
