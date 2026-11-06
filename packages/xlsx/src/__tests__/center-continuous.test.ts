import {expect, it} from "vitest";
import {parseSpreadsheetMlStyles, writeSpreadsheetMlStyles} from "../spreadsheetml-styles";
import type {XlsxCompatibilityWarningCode} from "../xlsx-workbook";

it("preserves the OOXML centre-across token while keeping justify, fill and distributed approximated", () => {
  const warnings: {code: XlsxCompatibilityWarningCode; message: string}[] = [];
  const sink = {add(code: XlsxCompatibilityWarningCode, message: string) {warnings.push({code, message});}};
  const bytes = new TextEncoder().encode(`<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
    <fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders>
    <cellXfs count="4"><xf><alignment horizontal="centerContinuous"/></xf><xf><alignment horizontal="justify"/></xf>
    <xf><alignment horizontal="fill"/></xf><xf><alignment horizontal="distributed"/></xf></cellXfs></styleSheet>`);
  const styles = parseSpreadsheetMlStyles(bytes, sink);
  expect(styles).toEqual([{alignment: {horizontal: "centerContinuous"}}, {}, {}, {}]);
  expect(warnings).toEqual([
    {code: "unsupported-cell-style", message: "Special horizontal alignment modes are approximated."},
    {code: "unsupported-cell-style", message: "Special horizontal alignment modes are approximated."},
    {code: "unsupported-cell-style", message: "Special horizontal alignment modes are approximated."},
  ]);
  const exported = writeSpreadsheetMlStyles(styles);
  expect(new TextDecoder().decode(exported)).toContain('horizontal="centerContinuous"');
  warnings.length = 0;
  expect(parseSpreadsheetMlStyles(exported, sink)).toEqual(styles);
  expect(warnings).toEqual([]);
});
