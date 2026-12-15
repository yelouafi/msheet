import {expect, it} from "vitest";
import {decodeXlsxCoreWorkbook, encodeXlsxCoreWorkbook} from "../index";

it("preserves explicit built-in DXF identities while leaving standalone custom codes literal", () => {
  const core = {dateSystem: "1900" as const, calculationMode: "automatic" as const, fullCalculationOnLoad: true,
    styles: [{}], differentialStyles: [{numberFormat: "m/d/yy", numberFormatId: 14}, {numberFormat: "m/d/yy h:mm", numberFormatId: 22}, {numberFormat: "m/d/yy"}, {numberFormat: "m/d/yyyy"}],
    sheets: [{name: "Dates", visibility: "visible" as const, showGridlines: true, frozenRows: 0, frozenColumns: 0, columns: [], rows: [], merges: [], cells: []}]};
  const pkg = encodeXlsxCoreWorkbook(core);
  const xml = new TextDecoder().decode(pkg.parts.get("xl/styles.xml"));
  expect(xml.match(/<dxf>.*?<\/dxf>/g)).toEqual([
    '<dxf><numFmt formatCode="m/d/yy" numFmtId="14"/></dxf>',
    '<dxf><numFmt formatCode="m/d/yy h:mm" numFmtId="22"/></dxf>',
    '<dxf><numFmt formatCode="m/d/yy" numFmtId="166"/></dxf>',
    '<dxf><numFmt formatCode="m/d/yyyy" numFmtId="167"/></dxf>',
  ]);
  const decoded = decodeXlsxCoreWorkbook(pkg);
  expect(decoded.warnings).toEqual([]);
  expect(decoded.workbook.differentialStyles).toEqual([
    {numberFormat: "m/d/yy", numberFormatId: 14}, {numberFormat: "m/d/yy h:mm", numberFormatId: 22}, {numberFormat: "m/d/yy"}, {numberFormat: "m/d/yyyy"},
  ]);
  const again = decodeXlsxCoreWorkbook(encodeXlsxCoreWorkbook(decoded.workbook));
  expect(again.workbook.differentialStyles).toEqual(core.differentialStyles);
});

it.each([-1, 0, 5, 14.5, 163, 164, NaN, Infinity, -Infinity])('rejects unsupported explicit DXF number-format id %s', numberFormatId => {
  const core = {dateSystem: '1900' as const, calculationMode: 'automatic' as const, fullCalculationOnLoad: true,
    styles: [{}], differentialStyles: [{numberFormat: 'm/d/yy', numberFormatId}],
    sheets: [{name: 'Dates', visibility: 'visible' as const, showGridlines: true, frozenRows: 0, frozenColumns: 0, columns: [], rows: [], merges: [], cells: []}]};
  expect(() => encodeXlsxCoreWorkbook(core)).toThrowError('A differential style number-format ID must identify a supported built-in format.');
});
