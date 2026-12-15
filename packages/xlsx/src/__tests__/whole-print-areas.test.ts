import {expect, it} from "vitest";
import {createOoxmlPackage} from "@msheet/ooxml";
import {decodeXlsxCoreWorkbook, encodeXlsxCoreWorkbook} from "../index";

function fixture(expression: string) {
  const pkg = encodeXlsxCoreWorkbook({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
    styles: [{}], sheets: [{name: "Sheet1", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      columns: [], rows: [], cells: [], merges: []}]});
  const parts = new Map(pkg.parts), path = "xl/workbook.xml";
  parts.set(path, new TextEncoder().encode(new TextDecoder().decode(parts.get(path)).replace("</workbook>",
    `<definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">${expression}</definedName></definedNames></workbook>`)));
  return createOoxmlPackage(parts);
}
it.each([
  ["Sheet1!$A:$C", [{start: {row: 0, col: 0}, end: {row: 1048575, col: 2}}], "'Sheet1'!$A:$C"],
  ["Sheet1!A:C", [{start: {row: 0, col: 0}, end: {row: 1048575, col: 2}}], "'Sheet1'!$A:$C"],
  ["Sheet1!$C:$A", [{start: {row: 0, col: 0}, end: {row: 1048575, col: 2}}], "'Sheet1'!$A:$C"],
  ["Sheet1!$1:$3", [{start: {row: 0, col: 0}, end: {row: 2, col: 16383}}], "'Sheet1'!$1:$3"],
  ["Sheet1!1:3", [{start: {row: 0, col: 0}, end: {row: 2, col: 16383}}], "'Sheet1'!$1:$3"],
  ["Sheet1!$3:$1", [{start: {row: 0, col: 0}, end: {row: 2, col: 16383}}], "'Sheet1'!$1:$3"],
  ["Sheet1!$A$1:$C$1048576", [{start: {row: 0, col: 0}, end: {row: 1048575, col: 2}}], "'Sheet1'!$A:$C"],
  ["Sheet1!$A:$XFD", [{start: {row: 0, col: 0}, end: {row: 1048575, col: 16383}}], "'Sheet1'!$1:$1048576"],
  ["Sheet1!$A:$C,Sheet1!$E$1:$E$10", [{start: {row: 0, col: 0}, end: {row: 1048575, col: 2}}, {start: {row: 0, col: 4}, end: {row: 9, col: 4}}], "'Sheet1'!$A:$C,'Sheet1'!$E$1:$E$10"],
] as const)("imports and exports whole print area %s", (expression, areas, exported) => {
  const decoded = decodeXlsxCoreWorkbook(fixture(expression));
  expect(decoded.warnings).toEqual([]);
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0].printSettings?.printArea).toEqual(areas);
  const pkg = encodeXlsxCoreWorkbook(decoded.workbook);
  expect(new TextDecoder().decode(pkg.parts.get("xl/workbook.xml"))).toContain(`>${exported}</definedName>`);
  expect(decodeXlsxCoreWorkbook(pkg).workbook.sheets[0].printSettings?.printArea).toEqual(areas);
});
it.each(["Sheet1!$C$3:$A$1", "Sheet1!A:XFE", "Sheet1!1:1048577", "Other!A:C"])("retains rejection warning for %s", expression => {
  const decoded = decodeXlsxCoreWorkbook(fixture(expression));
  expect(decoded.workbook.sheets[0].printSettings?.printArea).toBeUndefined();
  expect(decoded.warnings).toEqual([{code: "print-settings", message: "Unsupported or cross-sheet print-area expressions were not imported.", sheetName: "Sheet1"}]);
});
