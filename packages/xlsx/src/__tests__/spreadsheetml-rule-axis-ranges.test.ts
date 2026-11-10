import {expect, it} from "vitest";
import {createOoxmlPackage} from "@msheet/ooxml";
import {decodeXlsxCoreWorkbook, encodeXlsxCoreWorkbook} from "../index";

function source(sqref: string, family: "CF" | "DV") {
  const pkg = encodeXlsxCoreWorkbook({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
    styles: [{}], sheets: [{name: "Sheet1", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      columns: [], rows: [], cells: [], merges: []}]});
  const parts = new Map(pkg.parts), path = "xl/worksheets/sheet1.xml";
  const rule = family === "CF" ? `<conditionalFormatting sqref="${sqref}"><cfRule type="expression" priority="1"><formula>C1&gt;5</formula></cfRule></conditionalFormatting>`
    : `<dataValidations count="1"><dataValidation type="custom" sqref="${sqref}"><formula1>C1&gt;5</formula1></dataValidation></dataValidations>`;
  parts.set(path, new TextEncoder().encode(new TextDecoder().decode(parts.get(path)).replace("</worksheet>", rule + "</worksheet>")));
  return createOoxmlPackage(parts);
}
const area = (row: number, col: number, endRow: number, endCol: number) => ({start: {row, col}, end: {row: endRow, col: endCol}});
it.each(["CF", "DV"] as const)("X3 accepts axis sqref and writes explicit endpoints for %s", family => {
  const cases = [
    ["C:C", [area(0, 2, 1048575, 2)], "C1:C1048576"],
    ["$C:$D", [area(0, 2, 1048575, 3)], "C1:D1048576"],
    ["5:5", [area(4, 0, 4, 16383)], "A5:XFD5"],
    ["$5:$7", [area(4, 0, 6, 16383)], "A5:XFD7"],
    ["C:C 7:7", [area(0, 2, 1048575, 2), area(6, 0, 6, 16383)], "C1:C1048576 A7:XFD7"],
  ] as const;
  expect(cases).toHaveLength(5);
  for (const [sqref, ranges, explicit] of cases) {
    const decoded = decodeXlsxCoreWorkbook(source(sqref, family));
    expect(decoded.workbook.sheets).toHaveLength(1);
    const rules = family === "CF" ? decoded.workbook.sheets[0].conditionalFormats : decoded.workbook.sheets[0].dataValidations;
    expect(rules).toHaveLength(1); expect(rules![0].ranges).toEqual(ranges);
    const xml = new TextDecoder().decode(encodeXlsxCoreWorkbook(decoded.workbook).parts.get("xl/worksheets/sheet1.xml"));
    expect(xml).toContain(`sqref="${explicit}"`);
  }
});
it.each(["CF", "DV"] as const)("X3 rejects partial axis sqref with the existing %s error", family => {
  for (const sqref of ["C:C5", "C1:C"]) expect(() => decodeXlsxCoreWorkbook(source(sqref, family)))
    .toThrow(`A ${family === "CF" ? "conditional-format" : "data-validation"} range is invalid: ${JSON.stringify(sqref)}.`);
});
