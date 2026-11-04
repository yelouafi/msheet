import { describe, expect, it } from "vitest";
import {
  parseSpreadsheetMlCustomColors,
  parseSpreadsheetMlStyles,
  writeSpreadsheetMlStyles,
} from "../spreadsheetml-styles";
import {
  applySpreadsheetMlTint,
  parseSpreadsheetMlTheme,
} from "../spreadsheetml-theme";
import type { XlsxCompatibilityWarningCode } from "../xlsx-workbook";

const text = (value: string) => new TextEncoder().encode(value);
const THEME = `<?xml version="1.0" encoding="UTF-8"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Test">
  <a:themeElements><a:clrScheme name="Test">
    <a:dk1><a:sysClr val="windowText" lastClr="101010"/></a:dk1>
    <a:lt1><a:sysClr val="window" lastClr="fefefe"/></a:lt1>
    <a:dk2><a:srgbClr val="202020"/></a:dk2>
    <a:lt2><a:srgbClr val="eeeeee"/></a:lt2>
    <a:accent1><a:srgbClr val="4472c4"/></a:accent1>
    <a:accent2><a:srgbClr val="ed7d31"/></a:accent2>
    <a:accent3><a:srgbClr val="a5a5a5"/></a:accent3>
    <a:accent4><a:srgbClr val="ffc000"/></a:accent4>
    <a:accent5><a:srgbClr val="5b9bd5"/></a:accent5>
    <a:accent6><a:srgbClr val="70ad47"/></a:accent6>
    <a:hlink><a:srgbClr val="0000ff"/></a:hlink>
    <a:folHlink><a:srgbClr val="800080"/></a:folHlink>
  </a:clrScheme></a:themeElements>
</a:theme>`;

function warningSink() {
  const warnings: Array<{ code: XlsxCompatibilityWarningCode; message: string }> = [];
  return {
    warnings,
    add(code: XlsxCompatibilityWarningCode, message: string) {
      warnings.push({ code, message });
    },
  };
}

describe("SpreadsheetML themes and style inheritance", () => {
  it("resolves theme/indexed colors, tint, and cellStyleXf inheritance", () => {
    const warnings = warningSink();
    const theme = parseSpreadsheetMlTheme(text(THEME), warnings);
    const styles = parseSpreadsheetMlStyles(text(`<?xml version="1.0" encoding="UTF-8"?>
      <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <fonts count="3">
          <font><color theme="1"/></font>
          <font><b/><color theme="4" tint="0.7999816888943144"/></font>
          <font><color indexed="8"/></font>
        </fonts>
        <fills count="4">
          <fill><patternFill patternType="none"/></fill>
          <fill><patternFill patternType="gray125"/></fill>
          <fill><patternFill patternType="solid"><fgColor theme="5" tint="-0.25"/></patternFill></fill>
          <fill><patternFill patternType="solid"><fgColor indexed="9"/></patternFill></fill>
        </fills>
        <borders count="2">
          <border><left/><right/><top/><bottom/><diagonal/></border>
          <border><left style="thin"><color theme="6"/></left><right/><top/><bottom/><diagonal/></border>
        </borders>
        <cellStyleXfs count="2">
          <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
          <xf numFmtId="14" fontId="1" fillId="2" borderId="1"><alignment horizontal="center"/></xf>
        </cellStyleXfs>
        <cellXfs count="4">
          <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
          <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="1"
            applyNumberFormat="0" applyFont="0" applyFill="0" applyBorder="0" applyAlignment="0"/>
          <xf numFmtId="2" fontId="2" fillId="3" borderId="0" xfId="1"
            applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
            <alignment horizontal="right"/>
          </xf>
          <xf xfId="1"/>
        </cellXfs>
        <colors><indexedColors>
          <rgbColor rgb="ff000000"/><rgbColor rgb="ffffffff"/><rgbColor rgb="ffff0000"/>
          <rgbColor rgb="ff00ff00"/><rgbColor rgb="ff0000ff"/><rgbColor rgb="ffffff00"/>
          <rgbColor rgb="ffff00ff"/><rgbColor rgb="ff00ffff"/><rgbColor rgb="ff123456"/>
          <rgbColor rgb="ff654321"/>
        </indexedColors></colors>
      </styleSheet>`), warnings, theme);

    expect(theme.colors).toEqual([
      "#101010", "#fefefe", "#202020", "#eeeeee",
      "#4472c4", "#ed7d31", "#a5a5a5", "#ffc000",
      "#5b9bd5", "#70ad47", "#0000ff", "#800080",
    ]);
    expect(applySpreadsheetMlTint("#4472c4", 0.7999816888943144)).toBe("#d9e2f3");
    expect(styles[1]).toEqual({
      numberFormat: "m/d/yy",
      numberFormatId: 14,
      font: { bold: true, color: {kind: "theme", slot: "accent1", tint: 0.7999816888943144} },
      fillColor: {kind: "theme", slot: "accent2", tint: -0.25},
      border: { left: { style: "thin", color: {kind: "theme", slot: "accent3"} } },
      alignment: { horizontal: "center" },
    });
    expect(styles[2]).toEqual({
      numberFormat: "0.00",
      numberFormatId: 2,
      font: { color: "#123456" },
      fillColor: "#654321",
      alignment: { horizontal: "right" },
    });
    expect(styles[3]).toEqual(styles[1]);
    expect(warnings.warnings.map((warning) => warning.code))
      .toContain("unsupported-cell-style");
  });

  it("rejects invalid theme/style references and writes a theme-independent default font", () => {
    const warnings = warningSink();
    expect(() => parseSpreadsheetMlTheme(text(`
      <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Broken"/>`), warnings))
      .toThrowError(/no color scheme/i);
    const theme = parseSpreadsheetMlTheme(text(THEME), warnings);
    expect(() => parseSpreadsheetMlStyles(text(`
      <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <fonts count="1"><font><color theme="4" tint="2"/></font></fonts>
        <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
        <borders count="1"><border/></borders>
        <cellXfs count="1"><xf xfId="9"/></cellXfs>
      </styleSheet>`), warnings, theme)).toThrowError(/tint/i);
    expect(() => parseSpreadsheetMlStyles(text(`
      <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <fonts count="1"><font><color rgb="ff000000" theme="4"/></font></fonts>
        <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
        <borders count="1"><border/></borders>
        <cellXfs count="1"><xf/></cellXfs>
      </styleSheet>`), warnings, theme)).toThrowError(/multiple color sources/i);

    const output = new TextDecoder().decode(writeSpreadsheetMlStyles([{}]));
    expect(output).toContain(`rgb="FF000000"`);
    expect(output).not.toContain(`theme="1"`);
  });

  it("reads and writes workbook MRU custom colors without retaining OOXML links", () => {
    const warnings = warningSink();
    const theme = parseSpreadsheetMlTheme(text(THEME), warnings);
    const input = text(`<?xml version="1.0" encoding="UTF-8"?>
      <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <colors>
          <indexedColors><rgbColor rgb="ff123456"/></indexedColors>
          <mruColors>
            <color rgb="ffabcdef"/>
            <color indexed="0"/>
            <color theme="4" tint="0.5"/>
          </mruColors>
        </colors>
      </styleSheet>`);

    expect(parseSpreadsheetMlCustomColors(input, warnings, theme)).toEqual([
      "#abcdef",
      "#123456",
      applySpreadsheetMlTint("#4472c4", 0.5),
    ]);
    expect(warnings.warnings.filter((warning) => warning.code === "custom-colors"))
      .toHaveLength(2);

    const output = writeSpreadsheetMlStyles([{}], [], ["#123456", "#abcdef"]);
    const outputXml = new TextDecoder().decode(output);
    const outputWarnings = warningSink();
    expect(outputXml).toContain(
      `<colors><mruColors><color rgb="FF123456"/><color rgb="FFABCDEF"/></mruColors></colors>`,
    );
    expect(parseSpreadsheetMlCustomColors(output, outputWarnings)).toEqual([
      "#123456",
      "#abcdef",
    ]);
    expect(outputWarnings.warnings).toEqual([]);
  });

  it("rejects malformed or non-canonical custom-color palettes", () => {
    const warnings = warningSink();
    const styles = (colors: string) => text(
      `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${colors}</styleSheet>`,
    );

    expect(() => parseSpreadsheetMlCustomColors(
      styles(`<colors/><colors/>`),
      warnings,
    )).toThrowError(/duplicate color collections/i);
    expect(() => parseSpreadsheetMlCustomColors(
      styles(`<colors><mruColors/></colors>`),
      warnings,
    )).toThrowError(/at least one color/i);
    expect(() => parseSpreadsheetMlCustomColors(
      styles(`<colors><mruColors><color rgb="ff123456" theme="4"/></mruColors></colors>`),
      warnings,
    )).toThrowError(/multiple color sources/i);
    expect(() => parseSpreadsheetMlCustomColors(
      styles(`<colors><mruColors><color rgb="ff123456"/></mruColors><indexedColors><rgbColor rgb="ff000000"/></indexedColors></colors>`),
      warnings,
    )).toThrowError(/must precede/i);
    expect(() => writeSpreadsheetMlStyles([{}], [], ["#ABCDEF"]))
      .toThrowError(/normalized RGB/i);
    expect(() => writeSpreadsheetMlStyles([{}], [], ["#abcdef", "#abcdef"]))
      .toThrowError(/unique normalized RGB/i);
  });
});
