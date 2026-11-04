import {expect, it} from "vitest";
import {createOoxmlPackage} from "@msheet/ooxml";
import {decodeXlsxCoreWorkbook, encodeXlsxCoreWorkbook, type XlsxCoreWorksheetRecord} from "../index";
const workbook = (patch: Partial<XlsxCoreWorksheetRecord> = {}) => ({dateSystem: "1900" as const,
  calculationMode: "automatic" as const, fullCalculationOnLoad: true, styles: [{}],
  sheets: [{name: "Zeros", visibility: "visible" as const, showGridlines: true, frozenRows: 0, frozenColumns: 0,
    columns: [], rows: [], cells: [], merges: [], ...patch}]});
it.each([["", true], [' showZeros="0"', false], [' showZeros="false"', false], [' showZeros="1"', true], [' showZeros="true"', true]] as const)(
  "reads sheetView%s as showZeros=%s", (attribute, expected) => {
    const pkg = encodeXlsxCoreWorkbook(workbook()), parts = new Map(pkg.parts);
    const xml = new TextDecoder().decode(parts.get("xl/worksheets/sheet1.xml"));
    parts.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(xml.replace('<sheetView ', `<sheetView${attribute} `)));
    const decoded = decodeXlsxCoreWorkbook(createOoxmlPackage(parts));
    expect(decoded.workbook.sheets).toHaveLength(1);
    expect(decoded.workbook.sheets[0]).toMatchObject({showZeros: expected});
    expect(decoded.warnings).toEqual([]);
  });
it.each([undefined, true, false])("writes showZeros only when false: %s", showZeros => {
  const pkg = encodeXlsxCoreWorkbook(workbook(showZeros === undefined ? {} : {showZeros}));
  const xml = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));
  if (showZeros === false) expect(xml).toContain('showZeros="0"');
  else expect(xml).not.toContain("showZeros");
  const decoded = decodeXlsxCoreWorkbook(pkg);
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0]).toMatchObject({showZeros: showZeros !== false});
});
