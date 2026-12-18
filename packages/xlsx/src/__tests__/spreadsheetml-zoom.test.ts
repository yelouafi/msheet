import {expect, it} from "vitest";
import {createOoxmlPackage} from "@msheet/ooxml";
import {decodeXlsxCoreWorkbook, encodeXlsxCoreWorkbook, type XlsxCoreWorksheetRecord} from "../index";

const workbook = (patch: Partial<XlsxCoreWorksheetRecord> = {}) => ({dateSystem: "1900" as const,
  calculationMode: "automatic" as const, fullCalculationOnLoad: true, styles: [{}],
  sheets: [{name: "Zoom", visibility: "visible" as const, showGridlines: true, frozenRows: 0, frozenColumns: 0,
    columns: [], rows: [], cells: [], merges: [], ...patch}]});
function readViews(views: string) {
  const pkg = encodeXlsxCoreWorkbook(workbook()), parts = new Map(pkg.parts);
  const xml = new TextDecoder().decode(parts.get("xl/worksheets/sheet1.xml"));
  parts.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(xml.replace(/<sheetViews>.*?<\/sheetViews>/, `<sheetViews>${views}</sheetViews>`)));
  return decodeXlsxCoreWorkbook(createOoxmlPackage(parts));
}
it.each([
  [' zoomScale="80" zoomScaleNormal="100" view="normal"', {zoomScale: "80", zoomScaleNormal: "100", view: "normal"}],
  [' zoomScale="5"', {zoomScale: "5"}],
  [' zoomScale="85.5" zoomScaleNormal="bad" view="pageLayout"', {zoomScale: "85.5", zoomScaleNormal: "bad", view: "pageLayout"}],
] as const)("reads raw zoom attributes%s without applying workbook policy", (attributes, expected) => {
  const result = readViews(`<sheetView workbookViewId="0"${attributes}/>`);
  expect(result.workbook.sheets).toHaveLength(1);
  expect(result.workbook.sheets[0]).toMatchObject(expected);
  expect(result.warnings).toEqual([]);
});
it.each([
  '<sheetView workbookViewId="1" zoomScale="30"/><sheetView workbookViewId="0" zoomScale="80" view="normal"/><sheetView workbookViewId="2" zoomScale="60"/>',
  '<sheetView workbookViewId="0" zoomScale="80" view="normal"/><sheetView workbookViewId="1" zoomScale="30"/>',
])("prefers the primary workbook sheetView: %s", views => {
  const result = readViews(views);
  expect(result.workbook.sheets).toHaveLength(1);
  expect(result.workbook.sheets[0]).toMatchObject({zoomScale: "80", view: "normal"});
  expect(result.workbook.sheets[0]).not.toHaveProperty("zoomScaleNormal");
});
it("selects an absent primary zoom instead of retaining another view's attributes", () => {
  const result = readViews('<sheetView workbookViewId="1" zoomScale="30"/><sheetView workbookViewId="0"/>');
  expect(result.workbook.sheets).toHaveLength(1);
  expect(result.workbook.sheets[0]).not.toHaveProperty("zoomScale");
  expect(result.workbook.sheets[0]).not.toHaveProperty("zoomScaleNormal");
  expect(result.workbook.sheets[0]).not.toHaveProperty("view");
});
it("uses the first sheetView when no primary view exists", () => {
  const result = readViews('<sheetView workbookViewId="2" zoomScale="85"/><sheetView workbookViewId="1" zoomScale="30"/>');
  expect(result.workbook.sheets).toHaveLength(1);
  expect(result.workbook.sheets[0].zoomScale).toBe("85");
});
it.each([
  {},
  {zoomScale: "100"},
  {zoomScale: "80", zoomScaleNormal: "80"},
  {zoomScaleNormal: "85"},
  {zoomScale: "60", view: "pageLayout"},
] satisfies Partial<XlsxCoreWorksheetRecord>[])("writes raw sheetView attributes independently: %j", attributes => {
  const pkg = encodeXlsxCoreWorkbook(workbook(attributes));
  const xml = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));
  for (const key of ["zoomScale", "zoomScaleNormal", "view"] as const) {
    if (attributes[key] === undefined) expect(xml).not.toContain(` ${key}=`);
    else expect(xml).toContain(` ${key}="${attributes[key]}"`);
  }
  const result = decodeXlsxCoreWorkbook(pkg);
  expect(result.workbook.sheets).toHaveLength(1);
  for (const key of ["zoomScale", "zoomScaleNormal", "view"] as const) {
    if (attributes[key] === undefined) expect(result.workbook.sheets[0]).not.toHaveProperty(key);
    else expect(result.workbook.sheets[0][key]).toBe(attributes[key]);
  }
});
it("resaves a decoded Page Layout view with its distinct current and Normal zooms", () => {
  const decoded = readViews('<sheetView workbookViewId="0" view="pageLayout" zoomScale="60" zoomScaleNormal="85"/>');
  const saved = encodeXlsxCoreWorkbook(decoded.workbook);
  const xml = new TextDecoder().decode(saved.parts.get("xl/worksheets/sheet1.xml"));
  expect(xml).toContain('view="pageLayout"');
  expect(xml).toContain('zoomScale="60"');
  expect(xml).toContain('zoomScaleNormal="85"');
  const reopened = decodeXlsxCoreWorkbook(saved);
  expect(reopened.workbook.sheets).toHaveLength(1);
  expect(reopened.workbook.sheets[0]).toMatchObject({view: "pageLayout", zoomScale: "60", zoomScaleNormal: "85"});
  expect(reopened.warnings).toEqual([]);
});

it.each([
  ['<sheetView workbookViewId="1" zoomScale="30" showGridLines="1" showZeros="1"><pane state="frozen" ySplit="2" xSplit="3"/></sheetView><sheetView workbookViewId="00" zoomScale="80" showGridLines="0" showZeros="0"/>', "80", false, false, 0, 0],
  ['<sheetView workbookViewId="0" zoomScale="80" showGridLines="0" showZeros="0"><pane state="frozen" ySplit="4" xSplit="1"/></sheetView><sheetView workbookViewId="1" zoomScale="30" showGridLines="1" showZeros="1"><pane state="frozen" ySplit="2" xSplit="3"/></sheetView>', "80", false, false, 4, 1],
  ['<sheetView workbookViewId="2" zoomScale="85" showGridLines="0" showZeros="0"><pane state="frozen" ySplit="3" xSplit="2"/></sheetView><sheetView workbookViewId="1" zoomScale="30" showGridLines="1" showZeros="1"><pane state="frozen" ySplit="2" xSplit="3"/></sheetView>', "85", false, false, 3, 2],
] as const)("selects all settings from the same numeric primary or first view: %s", (views, zoom, showGridlines, showZeros, frozenRows, frozenColumns) => {
  const decoded = readViews(views);
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0]).toMatchObject({zoomScale: zoom, showGridlines, showZeros, frozenRows, frozenColumns});
  expect(decoded.warnings).toEqual([]);
});
