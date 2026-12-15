import {resolveColor, resolvedColorHex} from "@msheet/color";
import {expect, it} from "vitest";
import {createOoxmlPackage} from "@msheet/ooxml";
import {decodeXlsxCoreWorkbook, encodeXlsxCoreWorkbook} from "../index";
import {parseSpreadsheetMlChart} from "../spreadsheetml-charts";
import {parseSpreadsheetMlConditionalFormats} from "../spreadsheetml-conditional-formats";
import {parseSpreadsheetMlCustomColors, parseSpreadsheetMlDifferentialStyles, parseSpreadsheetMlStyles} from "../spreadsheetml-styles";
import {parseSpreadsheetMlTheme, spreadsheetMlColorTheme, resolveSpreadsheetMlColor} from "../spreadsheetml-theme";
import type {XlsxCompatibilityWarningCode} from "../xlsx-workbook";

const text = (value: string) => new TextEncoder().encode(value);
// Source XML is named DrawingML order. This deliberately non-Office palette is
// independent of the literal numeric SpreadsheetML oracle below.
const palette = `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <a:themeElements><a:clrScheme name="Custom">
    <a:dk1><a:sysClr val="windowText" lastClr="404040"/></a:dk1>
    <a:lt1><a:srgbClr val="F0E1D2"/></a:lt1>
    <a:dk2><a:srgbClr val="334455"/></a:dk2>
    <a:lt2><a:srgbClr val="C0C0C0"/></a:lt2>
    <a:accent1><a:srgbClr val="123456"/></a:accent1>
    <a:accent2><a:srgbClr val="654321"/></a:accent2>
    <a:accent3><a:srgbClr val="2468AC"/></a:accent3>
    <a:accent4><a:srgbClr val="AC6824"/></a:accent4>
    <a:accent5><a:srgbClr val="13579B"/></a:accent5>
    <a:accent6><a:srgbClr val="B97531"/></a:accent6>
    <a:hlink><a:srgbClr val="56789A"/></a:hlink>
    <a:folHlink><a:srgbClr val="A98765"/></a:folHlink>
  </a:clrScheme></a:themeElements></a:theme>`;
const numericOracle = [
  "#f0e1d2", "#404040", "#c0c0c0", "#334455", "#123456", "#654321",
  "#2468ac", "#ac6824", "#13579b", "#b97531", "#56789a", "#a98765",
];
function sink() {
  const warnings: Array<{code: XlsxCompatibilityWarningCode; message: string}> = [];
  return {warnings, add(code: XlsxCompatibilityWarningCode, message: string) {warnings.push({code, message});}};
}
const stylesXml = (body: string) => text(`<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${body}</styleSheet>`);

it("resolves all 12 numeric cell slots from the source palette for fonts, fills and borders", () => {
  const warnings = sink(), theme = parseSpreadsheetMlTheme(text(palette), warnings);
  const slots = Array.from({length: 12}, (_, i) => i);
  const styles = parseSpreadsheetMlStyles(stylesXml(`
    <fonts count="13"><font/>${slots.map(i => `<font><color theme="${i}"/></font>`).join("")}</fonts>
    <fills count="12">${slots.map(i => `<fill><patternFill patternType="solid"><fgColor theme="${i}"/></patternFill></fill>`).join("")}</fills>
    <borders count="12">${slots.map(i => `<border><left style="thin"><color theme="${i}"/></left></border>`).join("")}</borders>
    <cellXfs count="12">${slots.map(i => `<xf fontId="${i + 1}" fillId="${i}" borderId="${i}"/>`).join("")}</cellXfs>`), warnings, theme);
  expect(numericOracle).toHaveLength(12);
  expect(styles).toHaveLength(12);
  const references = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"].map(slot => ({kind: "theme", slot}));
  for (const colors of [styles.map(style => style.font!.color!), styles.map(style => style.fillColor!), styles.map(style => style.border!.left!.color!)]) {
    expect(colors).toEqual(references);
    expect(colors.map(color => resolvedColorHex(resolveColor(color, spreadsheetMlColorTheme(theme))))).toEqual(numericOracle);
  }
  expect(warnings.warnings).toHaveLength(0);
});

it("translates low and later numeric slots in inherited and differential styles and MRU colors", () => {
  const warnings = sink(), theme = parseSpreadsheetMlTheme(text(palette), warnings);
  const components = (slot: number) => `<font><color theme="${slot}"/></font><fill><patternFill patternType="solid"><fgColor theme="${slot}"/></patternFill></fill><border><left style="thin"><color theme="${slot}"/></left></border>`;
  const xml = stylesXml(`
    <fonts count="3"><font/><font><color theme="1"/></font><font><color theme="10"/></font></fonts>
    <fills count="2"><fill><patternFill patternType="solid"><fgColor theme="1"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor theme="10"/></patternFill></fill></fills>
    <borders count="2"><border><left style="thin"><color theme="1"/></left></border><border><left style="thin"><color theme="10"/></left></border></borders>
    <cellStyleXfs count="2"><xf fontId="1" fillId="0" borderId="0"/><xf fontId="2" fillId="1" borderId="1"/></cellStyleXfs>
    <cellXfs count="2"><xf xfId="0"/><xf xfId="1"/></cellXfs>
    <dxfs count="2"><dxf>${components(2)}</dxf><dxf>${components(11)}</dxf></dxfs>
    <colors><mruColors><color theme="3"/><color theme="4"/></mruColors></colors>`);
  const inherited = parseSpreadsheetMlStyles(xml, warnings, theme);
  expect(inherited).toHaveLength(2);
  expect(inherited).toEqual([
    {font: {color: {kind: "theme", slot: "dk1"}}, fillColor: {kind: "theme", slot: "dk1"}, border: {left: {style: "thin", color: {kind: "theme", slot: "dk1"}}}},
    {font: {color: {kind: "theme", slot: "hlink"}}, fillColor: {kind: "theme", slot: "hlink"}, border: {left: {style: "thin", color: {kind: "theme", slot: "hlink"}}}},
  ]);
  const differential = parseSpreadsheetMlDifferentialStyles(xml, warnings, theme);
  expect(differential).toHaveLength(2);
  expect(differential).toEqual([
    {font: {color: "#c0c0c0"}, fillColor: "#c0c0c0", border: {left: {style: "thin", color: "#c0c0c0"}}},
    {font: {color: "#a98765"}, fillColor: "#a98765", border: {left: {style: "thin", color: "#a98765"}}},
  ]);
  expect(warnings.warnings).toEqual(Array.from({length: 6}, () => ({code: "conditional-formats", message: "Theme-linked conditional-format colors are imported as concrete RGB colors."})));
  expect(parseSpreadsheetMlCustomColors(xml, warnings, theme)).toEqual(["#334455", "#123456"]);
});

it("uses numeric slots in conditional-format colors and worksheet tabs", () => {
  const warnings = sink(), theme = parseSpreadsheetMlTheme(text(palette), warnings);
  const rules = parseSpreadsheetMlConditionalFormats(text(`<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
    <conditionalFormatting sqref="A1:A2"><cfRule type="colorScale" priority="1"><colorScale>
      <cfvo type="min"/><cfvo type="max"/><color theme="0"/><color theme="5"/>
    </colorScale></cfRule></conditionalFormatting></worksheet>`), 0, warnings, "Sheet1", theme);
  expect(rules).toHaveLength(1);
  expect(rules[0]?.condition).toMatchObject({type: "colorScale", minColor: "#f0e1d2", maxColor: "#654321"});
  const base = encodeXlsxCoreWorkbook({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true, styles: [{}],
    sheets: [1, 10].map((_, i) => ({name: `Sheet${i + 1}`, visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0, columns: [], rows: [], cells: [], merges: [], tabColor: "#abcdef"}))});
  const parts = new Map(base.parts);
  for (const [part, slot] of [["xl/worksheets/sheet1.xml", 1], ["xl/worksheets/sheet2.xml", 10]] as const) {
    parts.set(part, text(new TextDecoder().decode(parts.get(part)).replace('rgb="FFABCDEF"', `theme="${slot}"`)));
  }
  parts.set("xl/theme/theme1.xml", text(palette));
  const decoded = decodeXlsxCoreWorkbook(createOoxmlPackage(parts));
  expect(decoded.workbook.sheets).toHaveLength(2);
  expect(decoded.workbook.sheets.map(sheet => sheet.tabColor)).toEqual(["#404040", "#56789a"]);
});

it("preserves low-slot positive, negative and zero tints, explicit RGB, white and system fallbacks", () => {
  const warnings = sink(), theme = parseSpreadsheetMlTheme(text(palette), warnings);
  const resolve = (slot: number, tint: number) => resolveSpreadsheetMlColor({theme: slot, tint}, theme, [], warnings);
  expect([resolve(1, 0.5), resolve(1, -0.5), resolve(1, 0)]).toEqual(["#9f9f9f", "#202020", "#404040"]);
  expect([resolve(2, 0.5), resolve(2, -0.5), resolve(2, 0)]).toEqual(["#dfdfdf", "#606060", "#c0c0c0"]);
  expect(resolveSpreadsheetMlColor({rgb: "#ffffff"}, theme, [], warnings)).toBe("#ffffff");
  expect(resolveSpreadsheetMlColor({rgb: "#404040"}, theme, [], warnings)).toBe("#404040");
  const system = parseSpreadsheetMlTheme(text(palette.replace(' lastClr="404040"', '').replace('<a:srgbClr val="F0E1D2"/>', '<a:sysClr val="window"/>')), warnings);
  expect(resolveSpreadsheetMlColor({theme: 1}, system, [], warnings)).toBe("#000000");
  expect(resolveSpreadsheetMlColor({theme: 0}, system, [], warnings)).toBe("#ffffff");
  const whiteStyles = parseSpreadsheetMlStyles(stylesXml('<fonts count="4"><font/><font><color theme="0"/></font><font><color rgb="FFFFFFFF"/></font><font><color rgb="FF404040"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="3"><xf fontId="1"/><xf fontId="2"/><xf fontId="3"/></cellXfs>'), warnings, system);
  expect(whiteStyles).toHaveLength(3);
  expect(whiteStyles.map(style => style.font?.color)).toEqual([{kind: "theme", slot: "lt1"}, "#ffffff", "#404040"]);
});

it("retains unresolved theme diagnostics and model defaults for absent themes and out-of-range slots", () => {
  const warnings = sink(), theme = parseSpreadsheetMlTheme(text(palette), warnings);
  expect(resolveSpreadsheetMlColor({theme: 1}, undefined, [], warnings)).toBeUndefined();
  expect(resolveSpreadsheetMlColor({theme: 12}, theme, [], warnings)).toBeUndefined();
  const incomplete = parseSpreadsheetMlTheme(text(palette.replace('<a:dk2><a:srgbClr val="334455"/></a:dk2>', '')), warnings);
  expect(resolveSpreadsheetMlColor({theme: 3}, incomplete, [], warnings)).toBeUndefined();
  expect(warnings.warnings).toEqual(Array.from({length: 3}, () => ({code: "unsupported-cell-style", message: "A theme-linked cell color could not be resolved and uses the supported model default."})));
  const styles = parseSpreadsheetMlStyles(stylesXml('<fonts count="2"><font/><font><color theme="1"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="1"><xf fontId="1"/></cellXfs>'), sink());
  expect(styles).toEqual([{}]);
});

it("keeps named chart colors and current aliases in DrawingML order with the custom palette", () => {
  const warnings = sink(), theme = parseSpreadsheetMlTheme(text(palette), warnings);
  const namedOracle = [
    ["dk1", "#404040"], ["tx1", "#404040"], ["lt1", "#f0e1d2"], ["bg1", "#f0e1d2"],
    ["dk2", "#334455"], ["tx2", "#334455"], ["lt2", "#c0c0c0"], ["bg2", "#c0c0c0"],
    ["accent1", "#123456"], ["hlink", "#56789a"], ["folHlink", "#a98765"],
  ];
  expect(namedOracle).toHaveLength(11);
  for (const [name, expected] of namedOracle) {
    const chart = parseSpreadsheetMlChart(text(`<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <c:chart><c:plotArea><c:pieChart><c:ser><c:idx val="0"/><c:order val="0"/>
        <c:spPr><a:solidFill><a:schemeClr val="${name}"/></a:solidFill></c:spPr>
        <c:cat><c:strRef><c:f>Sheet1!$A$2:$A$3</c:f></c:strRef></c:cat>
        <c:val><c:numRef><c:f>Sheet1!$B$2:$B$3</c:f></c:numRef></c:val>
      </c:ser></c:pieChart></c:plotArea></c:chart></c:chartSpace>`), ["Sheet1"], "Custom", {row: 0, col: 3, offsetX: 0, offsetY: 0, width: 360, height: 240}, 1, warnings, "Sheet1", theme);
    expect(chart?.series, name).toHaveLength(1);
    expect(chart?.series?.[0]?.style?.fill?.color, name).toBe(expected);
  }
});

it("writes inverse numeric slots and canonical tints without interning equal-looking RGB with references", () => {
  const source = encodeXlsxCoreWorkbook({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
    colorTheme: {colors: {lt1: "#f0e1d2", dk1: "#404040", lt2: "#c0c0c0", dk2: "#334455", accent1: "#123456", accent2: "#654321", accent3: "#2468ac", accent4: "#ac6824", accent5: "#13579b", accent6: "#b97531", hlink: "#56789a", folHlink: "#a98765"}},
    defaultFontColor: {kind: "theme", slot: "dk1"},
    styles: [{}, ...[0.5, -0.5, 0, -0].map(tint => ({font: {color: {kind: "theme" as const, slot: "dk1" as const, tint}}, fillColor: {kind: "theme" as const, slot: "dk1" as const, tint}, border: {left: {style: "thin", color: {kind: "theme" as const, slot: "dk1" as const, tint}}}})), {font: {color: "#404040"}, fillColor: "#404040", border: {left: {style: "thin", color: "#404040"}}}],
    sheets: [{name: "Test", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0, columns: [], rows: [], cells: [], merges: []}]});
  const xml = new TextDecoder().decode(source.parts.get("xl/styles.xml"));
  expect(xml).toContain('<fonts count="5">');
  expect(xml).toContain('<fills count="6">');
  expect(xml).toContain('<borders count="5">');
  // Font, fill foreground/background, and border keep the same reference.
  expect(xml.match(/theme="1" tint="0.5"/g)).toHaveLength(4);
  expect(xml.match(/theme="1" tint="-0.5"/g)).toHaveLength(4);
  expect(xml).not.toContain('tint="0"'); expect(xml).not.toContain('tint="-0"');
  const decoded = decodeXlsxCoreWorkbook(source);
  expect(decoded.workbook.styles).toHaveLength(6);
  expect(decoded.workbook.styles.slice(1).map(style => style.font?.color)).toEqual([
    {kind: "theme", slot: "dk1", tint: 0.5}, {kind: "theme", slot: "dk1", tint: -0.5}, {kind: "theme", slot: "dk1"}, {kind: "theme", slot: "dk1"}, "#404040",
  ]);
  expect(decoded.workbook.defaultFontColor).toEqual({kind: "theme", slot: "dk1"});
  expect(decoded.warnings).toEqual([]);
});
