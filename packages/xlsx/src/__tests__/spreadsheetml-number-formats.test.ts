import {expect, it} from "vitest";
import {parseSpreadsheetMlNumberFormats, parseSpreadsheetMlStyles, writeSpreadsheetMlStyles} from "../spreadsheetml-styles";
import {parseSpreadsheetMlPivotTableDefinition} from "../spreadsheetml-pivot-tables";
import {writeSpreadsheetMlPivotTableDefinition} from "../spreadsheetml-pivot-tables-writer";
import {XlsxWorkbookFormatError} from "../xlsx-workbook";

const encode = (xml: string) => new TextEncoder().encode(xml);
const decode = (bytes: Uint8Array) => new TextDecoder().decode(bytes);
const namespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const warnings = {add: () => {throw Error("Unexpected format warning");}};
function stylesXml(definitions = "") {
  return encode(`<styleSheet xmlns="${namespace}">${definitions}<fonts count="1"><font/></fonts><fills count="2"><fill/><fill/></fills><borders count="1"><border/></borders><cellXfs count="6"><xf numFmtId="14"/><xf numFmtId="22"/><xf numFmtId="164"/><xf numFmtId="15"/><xf numFmtId="16"/><xf numFmtId="17"/></cellXfs></styleSheet>`);
}

it("reads invariant built-in date codes and distinguishes a custom code with the same spelling", () => {
  expect(parseSpreadsheetMlStyles(stylesXml('<numFmts count="1"><numFmt numFmtId="164" formatCode="m/d/yy"/></numFmts>'), warnings)).toEqual([
    {numberFormat: "m/d/yy", numberFormatId: 14},
    {numberFormat: "m/d/yy h:mm", numberFormatId: 22},
    {numberFormat: "m/d/yy"},
    {numberFormat: "d-mmm-yy", numberFormatId: 15},
    {numberFormat: "d-mmm", numberFormatId: 16},
    {numberFormat: "mmm-yy", numberFormatId: 17},
  ]);
});

it.each(["yyyy.mm.dd", "m/d/yy"])("lets a custom definition of id 14 (%s) win without a built-in identity", code => {
  const styles = parseSpreadsheetMlStyles(stylesXml(`<numFmts count="2"><numFmt numFmtId="14" formatCode="${code}"/><numFmt numFmtId="164" formatCode="m/d/yy"/></numFmts>`), warnings);
  expect(styles).toHaveLength(6);
  expect(styles[0]).toEqual({numberFormat: code});
});

it("writes explicit date ids without definitions and literal date codes as custom formats", () => {
  const output = writeSpreadsheetMlStyles([{numberFormatId: 14}, {numberFormatId: 22}]);
  expect(decode(output)).toContain('numFmtId="14"');
  expect(decode(output)).toContain('numFmtId="22"');
  expect(decode(output)).not.toContain("<numFmt ");
  expect(parseSpreadsheetMlStyles(output, warnings)).toEqual([
    {numberFormat: "m/d/yy", numberFormatId: 14}, {numberFormat: "m/d/yy h:mm", numberFormatId: 22},
  ]);
  const custom = writeSpreadsheetMlStyles([{numberFormat: "mm-dd-yy"}, {numberFormat: "m/d/yy"}, {numberFormat: "m/d/yy h:mm"}]);
  expect(decode(custom)).toContain('<numFmts count="3">');
  expect(decode(custom)).toContain('<numFmt formatCode="mm-dd-yy" numFmtId="164"/>');
  expect(decode(custom)).toContain('<numFmt formatCode="m/d/yy" numFmtId="165"/>');
  expect(decode(custom)).toContain('<numFmt formatCode="m/d/yy h:mm" numFmtId="166"/>');
  expect(parseSpreadsheetMlStyles(custom, warnings)).toEqual([
    {numberFormat: "mm-dd-yy"}, {numberFormat: "m/d/yy"}, {numberFormat: "m/d/yy h:mm"},
  ]);
});

it.each([-1, 0, 5, 14.5, 163, 164, NaN, Infinity, -Infinity])("rejects invalid explicit cell number-format id %s", numberFormatId => {
  expect(() => writeSpreadsheetMlStyles([{numberFormatId, numberFormat: "0.00"}])).toThrowError(
    new XlsxWorkbookFormatError("invalid-file", "A cell style number-format ID must identify a supported built-in format."),
  );
});

it("writes supported explicit non-date built-in ids without custom definitions", () => {
  const output = writeSpreadsheetMlStyles([{numberFormatId: 1}, {numberFormatId: 2}, {numberFormatId: 49}]);
  expect(decode(output)).not.toContain("<numFmt ");
  expect(parseSpreadsheetMlStyles(output, warnings)).toEqual([
    {numberFormat: "0", numberFormatId: 1},
    {numberFormat: "0.00", numberFormatId: 2},
    {numberFormat: "@", numberFormatId: 49},
  ]);
});

it.each([
  {id: 14, expected: {displayFormat: "m/d/yy", numberFormatId: 14}},
  {id: 22, expected: {displayFormat: "m/d/yy h:mm", numberFormatId: 22}},
  {id: 164, expected: {displayFormat: "m/d/yy"}},
])("resolves Pivot format $id with the same built-in identity rules as cells", ({id, expected}) => {
  const formats = parseSpreadsheetMlNumberFormats(stylesXml('<numFmts count="1"><numFmt numFmtId="164" formatCode="m/d/yy"/></numFmts>'));
  const pivot = parseSpreadsheetMlPivotTableDefinition(encode(`<pivotTableDefinition xmlns="${namespace}" name="Dates" cacheId="1"><location ref="C1:D2"/><pivotFields count="1"><pivotField dataField="1"/></pivotFields><dataFields count="1"><dataField name="Date" fld="0" subtotal="max" numFmtId="${id}"/></dataFields></pivotTableDefinition>`), formats, warnings, "Dates");
  expect(pivot.dataFields).toEqual([{fieldIndex: 0, name: "Date", aggregation: "max", ...expected, valueCalculation: "normal"}]);
  if (id < 164) {
    const xml = decode(writeSpreadsheetMlPivotTableDefinition(pivot, {cacheId: 1, refreshOnLoad: false, fields: [{name: "Date", sharedItems: []}], records: []}));
    expect(xml).toContain(`numFmtId="${id}"`);
  }
});

it("does not label a redefined Pivot id 14 as built-in", () => {
  const formats = parseSpreadsheetMlNumberFormats(encode(`<styleSheet xmlns="${namespace}"><numFmts count="1"><numFmt numFmtId="14" formatCode="yyyy.mm.dd"/></numFmts></styleSheet>`));
  const pivot = parseSpreadsheetMlPivotTableDefinition(encode(`<pivotTableDefinition xmlns="${namespace}" name="Dates" cacheId="1"><location ref="C1:D2"/><pivotFields count="1"><pivotField dataField="1"/></pivotFields><dataFields count="1"><dataField name="Date" fld="0" numFmtId="14"/></dataFields></pivotTableDefinition>`), formats, warnings, "Dates");
  expect(pivot.dataFields).toEqual([{fieldIndex: 0, name: "Date", aggregation: "sum", displayFormat: "yyyy.mm.dd", valueCalculation: "normal"}]);
});


it("writes explicit number-format ids even when their codes disagree", () => {
  const output = writeSpreadsheetMlStyles([
    {numberFormatId: 14, numberFormat: "0.00"},
    {numberFormatId: 22, numberFormat: "0%"},
  ]);
  const xml = decode(output);
  expect(xml).not.toContain("<numFmt ");
  expect(xml).not.toContain("<numFmts");
  expect(parseSpreadsheetMlStyles(output, warnings)).toEqual([
    {numberFormat: "m/d/yy", numberFormatId: 14},
    {numberFormat: "m/d/yy h:mm", numberFormatId: 22},
  ]);
  expect([...xml.matchAll(/<xf\b[^>]*numFmtId="(\d+)"/g)].map(match => match[1])).toEqual(["0", "14", "22"]);
});

it("reads a redefined id 22 as a custom code for cells and Pivot measures", () => {
  const bytes = stylesXml('<numFmts count="2"><numFmt numFmtId="22" formatCode="yyyy.mm.dd"/><numFmt numFmtId="164" formatCode="m/d/yy"/></numFmts>');
  expect(parseSpreadsheetMlStyles(bytes, warnings)).toEqual([
    {numberFormat: "m/d/yy", numberFormatId: 14},
    {numberFormat: "yyyy.mm.dd"},
    {numberFormat: "m/d/yy"},
    {numberFormat: "d-mmm-yy", numberFormatId: 15},
    {numberFormat: "d-mmm", numberFormatId: 16},
    {numberFormat: "mmm-yy", numberFormatId: 17},
  ]);
  const formats = parseSpreadsheetMlNumberFormats(bytes);
  expect(formats.get(22)).toEqual({numberFormat: "yyyy.mm.dd"});
  const pivot = parseSpreadsheetMlPivotTableDefinition(encode(`<pivotTableDefinition xmlns="${namespace}" name="Dates" cacheId="1"><location ref="C1:D2"/><pivotFields count="1"><pivotField dataField="1"/></pivotFields><dataFields count="1"><dataField name="Date" fld="0" numFmtId="22"/></dataFields></pivotTableDefinition>`), formats, warnings, "Dates");
  expect(pivot.dataFields).toEqual([{fieldIndex: 0, name: "Date", aggregation: "sum", displayFormat: "yyyy.mm.dd", valueCalculation: "normal"}]);
});

it('DUR-b round-trips elapsed and fractional built-ins while retaining literal mmss.0', () => {
  const output = writeSpreadsheetMlStyles([{numberFormat: '[h]:mm:ss'}, {numberFormat: 'mm:ss.0'}, {numberFormat: 'mmss.0'}]);
  const xml = decode(output);
  expect(xml).toContain('numFmtId="46"');
  expect(xml).toContain('numFmtId="47"');
  expect(xml).toContain('<numFmts count="1">');
  expect(xml).toContain('<numFmt formatCode="mmss.0" numFmtId="164"/>');
  expect(parseSpreadsheetMlStyles(output, warnings)).toEqual([
    {numberFormat: '[h]:mm:ss', numberFormatId: 46},
    {numberFormat: 'mm:ss.0', numberFormatId: 47},
    {numberFormat: 'mmss.0'},
  ]);
});
