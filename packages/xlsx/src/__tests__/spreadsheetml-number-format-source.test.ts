import {expect, it} from "vitest";
import {parseSpreadsheetMlStyles, writeSpreadsheetMlStyles} from "../spreadsheetml-styles";
import type {XlsxCompatibilityWarningCode} from "../xlsx-workbook";

it("retains escaped trailing spaces and numeric XML tab entities in standalone cell styles", () => {
  const warnings: XlsxCompatibilityWarningCode[] = [];
  const sink = {add(code: XlsxCompatibilityWarningCode) {warnings.push(code);}};
  const input = new TextEncoder().encode(`<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
    <numFmts count="2"><numFmt numFmtId="164" formatCode="#,##0.00_ ;[Red]\\-#,##0.00\\ "/>
      <numFmt numFmtId="165" formatCode="0.00\\&#9;"/></numFmts>
    <fonts count="1"><font/></fonts>
    <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
    <borders count="1"><border/></borders>
    <cellXfs count="2"><xf numFmtId="164"/><xf numFmtId="165"/></cellXfs></styleSheet>`);
  const styles = parseSpreadsheetMlStyles(input, sink);
  expect(styles).toEqual([{numberFormat: "#,##0.00_ ;[Red]\\-#,##0.00\\ "}, {numberFormat: "0.00\\\t"}]);
  const bytes = writeSpreadsheetMlStyles(styles);
  const xml = new TextDecoder().decode(bytes);
  expect(xml).toContain('formatCode="#,##0.00_ ;[Red]\\-#,##0.00\\ "');
  expect(xml).toContain('formatCode="0.00\\&#x9;"');
  expect(parseSpreadsheetMlStyles(bytes, sink)).toEqual(styles);
  expect(warnings).toEqual([]);
});
