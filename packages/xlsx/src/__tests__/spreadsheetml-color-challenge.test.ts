import {expect, it} from "vitest";
import {createOoxmlPackage, writeOoxmlArchive} from "@msheet/ooxml";
import {readXlsx, encodeXlsxCoreWorkbook} from "../index";
import {parseSpreadsheetMlCustomTableStyles, writeSpreadsheetMlStyles} from "../spreadsheetml-styles";

const text = (value: string) => new TextEncoder().encode(value);
const xml = (body: string) => text(`<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${body}</styleSheet>`);
function source(styles: Uint8Array, partial = false) {
  const base = encodeXlsxCoreWorkbook({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
    styles: [{}], sheets: [{name: "Colors", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0, columns: [], rows: [], cells: [], merges: []}]});
  const parts = new Map(base.parts);
  parts.set("xl/styles.xml", styles);
  if (partial) parts.set("xl/theme/theme1.xml", text(`<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="Partial"><a:dk1><a:srgbClr val="404040"/></a:dk1></a:clrScheme></a:themeElements></a:theme>`));
  return createOoxmlPackage(parts);
}

it("preserves absent table-style DXF references through standalone read and write", async () => {
  const styles = xml('<tableStyles count="1"><tableStyle name="External" pivot="0" table="1" count="2"><tableStyleElement type="firstRowStripe" size="2"/><tableStyleElement type="headerRow" dxfId="0"/></tableStyle></tableStyles>');
  const definitions = parseSpreadsheetMlCustomTableStyles(styles, 1);
  expect(definitions).toEqual([{name: "External", pivot: false, table: true, elements: [{type: "firstRowStripe", size: 2}, {type: "headerRow", differentialStyleIndex: 0}]}]);
  const written = writeSpreadsheetMlStyles([{}], [{font: {bold: true}}], [], "#000000", definitions);
  expect(new TextDecoder().decode(written)).toContain('<tableStyleElement size="2" type="firstRowStripe"/>');
  const decoded = await readXlsx(await writeOoxmlArchive(source(written)));
  expect(decoded.workbook.customTableStyles).toEqual(definitions);
  expect(decoded.workbook.differentialStyles).toEqual([{font: {bold: true}}]);
});

it.each(["-1", "bogus", "1"])("rejects a present invalid or out-of-range table-style DXF %s", index => {
  const input = xml(`<tableStyles><tableStyle name="External"><tableStyleElement type="headerRow" dxfId="${index}"/></tableStyle></tableStyles>`);
  expect(() => parseSpreadsheetMlCustomTableStyles(input, 1)).toThrow();
  expect(() => writeSpreadsheetMlStyles([{}], [{}], [], "#000000", [{name: "External", pivot: false, table: true, elements: [{type: "headerRow", differentialStyleIndex: Number(index)}]}])).toThrow("A custom table style references a missing differential style.");
});

it("keeps both partial-palette conversion and missing-color reasons bounded in a physical workbook", async () => {
  const decoded = await readXlsx(await writeOoxmlArchive(source(xml('<fonts count="3"><font><color theme="1"/></font><font><color theme="3"/></font><font><color theme="3"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="3"><xf fontId="0"/><xf fontId="1"/><xf fontId="2"/></cellXfs>'), true)));
  expect(decoded.workbook.colorTheme).toBeUndefined();
  expect(decoded.workbook.defaultFontColor).toBe("#404040");
  expect(decoded.workbook.styles).toEqual([{}, {}, {}]);
  expect(decoded.warnings).toEqual([
    {code: "unsupported-cell-style", message: "Theme-linked cell colors are imported as concrete RGB colors."},
    {code: "unsupported-cell-style", message: "A theme-linked cell color could not be resolved and uses the supported model default."},
  ]);
});

it("drops theme12 font fill and border references under a complete physical palette without guessing a slot", async () => {
  const decoded = await readXlsx(await writeOoxmlArchive(source(xml('<fonts count="2"><font/><font><color theme="12"/></font></fonts><fills count="1"><fill><patternFill patternType="solid"><fgColor theme="12"/></patternFill></fill></fills><borders count="1"><border><left style="thin"><color theme="12"/></left></border></borders><cellXfs count="1"><xf fontId="1" fillId="0" borderId="0"/></cellXfs>'))));
  expect(decoded.workbook.colorTheme?.colors.dk1).toBe("#000000");
  expect(decoded.workbook.styles).toEqual([{border: {left: {style: "thin"}}}]);
  expect(decoded.automaticFontStyleIndexes).toBeUndefined();
  expect(decoded.warnings).toEqual([{code: "unsupported-cell-style", message: "A theme-linked cell color could not be resolved and uses the supported model default."}]);
});
