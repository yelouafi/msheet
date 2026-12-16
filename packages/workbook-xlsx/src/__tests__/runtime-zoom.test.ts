import {expect, it} from "vitest";
import {createOoxmlPackage, writeOoxmlArchive, readOoxmlArchive} from "@msheet/ooxml";
import {encodeXlsxCoreWorkbook} from "@msheet/xlsx";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

async function fixture(views: string | readonly string[]) {
  const sheetViews = typeof views === "string" ? [views] : views;
  const pkg = encodeXlsxCoreWorkbook({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
    styles: [{}], sheets: sheetViews.map((_, index) => ({name: index === 0 ? "Zoom" : `Zoom ${index + 1}`,
      visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      columns: [], rows: [], cells: [], merges: []}))}), parts = new Map(pkg.parts);
  for (const [index, view] of sheetViews.entries()) {
    const path = `xl/worksheets/sheet${index + 1}.xml`;
    const xml = new TextDecoder().decode(parts.get(path));
    parts.set(path, new TextEncoder().encode(xml.replace(/<sheetViews>.*?<\/sheetViews>/, `<sheetViews>${view}</sheetViews>`)));
  }
  return writeOoxmlArchive(createOoxmlPackage(parts));
}
it.each([
  ['zoomScale="80" zoomScaleNormal="80"', 80],
  ['zoomScale="80" zoomScaleNormal="100"', 80],
  ['view="normal" zoomScale="80" zoomScaleNormal="85"', 80],
  // Excel probe 2026-12-16: a lone zoomScaleNormal in Normal view opens at 100%; zoomScaleNormal="0" is the default.
  ['zoomScaleNormal="85"', 100],
  ['zoomScale="80" zoomScaleNormal="0"', 80],
  ['view="pageLayout" zoomScaleNormal="0"', 100],
  ['zoomScale="0"', 100],
  ['view="pageLayout" zoomScaleNormal="85"', 85],
  ['view="pageLayout" zoomScale="60" zoomScaleNormal="85"', 85],
  ['view="pageBreakPreview" zoomScale="60"', 100],
  ['view="pageBreakPreview" zoomScale="60" zoomScaleNormal="85" zoomScaleSheetLayoutView="120"', 85],
  ['view="pageBreakPreview" zoomScale="60" zoomScaleSheetLayoutView="120"', 100],
  ['view="pageLayout" zoomScale="60"', 100],
  ['zoomScale="100"', 100],
  ['', 100],
] as const)("imports Normal zoom from %s as %s", async (attributes, expected) => {
  const imported = await new RuntimeWorkbookXlsxAdapter().import(await fixture(`<sheetView workbookViewId="0" ${attributes}/>`));
  expect(imported.document.sheetOrder).toEqual(["sheet-1"]);
  expect(imported.diagnostics).toEqual([]);
  if (expected === 100) expect(imported.document.sheets["sheet-1"]).not.toHaveProperty("zoom");
  else expect(imported.document.sheets["sheet-1"].zoom).toBe(expected);
  const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {expect(loaded.runtime.snapshot().sheet("sheet-1").zoom).toBe(expected);}
  finally {loaded.runtime.dispose();}
});
it.each([
  ["5", 10], ["999", 400], ["84.6", 85], ["-5", 100], ["bad", 100],
  ["", 100], ["NaN", 100], ["Infinity", 100], ["0x50", 100],
] as const)("approximates invalid or noncanonical XLSX zoom %s as %s with a diagnostic", async (raw, expected) => {
  const imported = await new RuntimeWorkbookXlsxAdapter().import(await fixture(`<sheetView workbookViewId="0" zoomScale="${raw}"/>`));
  expect(imported.document.sheetOrder).toEqual(["sheet-1"]);
  if (expected === 100) expect(imported.document.sheets["sheet-1"]).not.toHaveProperty("zoom");
  else expect(imported.document.sheets["sheet-1"].zoom).toBe(expected);
  expect(imported.diagnostics).toEqual([{severity: "warning", code: "unsupported-content", sheetName: "Zoom",
    message: `Worksheet zoom ${JSON.stringify(raw)} was approximated as ${expected}%.`}]);
});
it("prefers workbookViewId zero when importing multiple sheet views", async () => {
  const imported = await new RuntimeWorkbookXlsxAdapter().import(await fixture(
    '<sheetView workbookViewId="1" zoomScale="30"/><sheetView workbookViewId="0" zoomScale="80"/><sheetView workbookViewId="2" zoomScale="60"/>'));
  expect(imported.document.sheetOrder).toEqual(["sheet-1"]);
  expect(imported.document.sheets["sheet-1"].zoom).toBe(80);
  expect(imported.diagnostics).toEqual([]);
});
it("imports conflicting view settings together from numeric workbookViewId zero", async () => {
  const imported = await new RuntimeWorkbookXlsxAdapter().import(await fixture(
    '<sheetView workbookViewId="1" zoomScale="30" showGridLines="1" showZeros="1"><pane state="frozen" ySplit="2" xSplit="3"/></sheetView><sheetView workbookViewId="00" zoomScale="80" showGridLines="0" showZeros="0"/>'));
  expect(imported.document.sheetOrder).toEqual(["sheet-1"]);
  expect(imported.document.sheets["sheet-1"]).toMatchObject({zoom: 80, showGridlines: false, showZeros: false, frozenRows: 0, frozenColumns: 0});
  expect(imported.diagnostics).toEqual([]);
});
it("keeps three sheet zooms isolated through XLSX import and re-export", async () => {
  const adapter = new RuntimeWorkbookXlsxAdapter();
  const imported = await adapter.import(await fixture([
    '<sheetView workbookViewId="0" zoomScale="80" zoomScaleNormal="80"/>',
    '<sheetView workbookViewId="0" zoomScale="125" zoomScaleNormal="125"/>',
    '<sheetView workbookViewId="0"/>',
  ]));
  expect(imported.diagnostics).toEqual([]);
  expect(imported.document.sheetOrder).toEqual(["sheet-1", "sheet-2", "sheet-3"]);
  expect(Object.keys(imported.document.sheets)).toHaveLength(3);
  expect(imported.document.sheets["sheet-1"].zoom).toBe(80);
  expect(imported.document.sheets["sheet-2"].zoom).toBe(125);
  expect(imported.document.sheets["sheet-3"]).not.toHaveProperty("zoom");
  const exported = await adapter.export(imported.document);
  expect(exported.diagnostics).toEqual([]);
  const archive = await readOoxmlArchive(exported.bytes);
  const first = new TextDecoder().decode(archive.parts.get("xl/worksheets/sheet1.xml"));
  const second = new TextDecoder().decode(archive.parts.get("xl/worksheets/sheet2.xml"));
  const third = new TextDecoder().decode(archive.parts.get("xl/worksheets/sheet3.xml"));
  expect(first).toContain('zoomScale="80"');
  expect(first).toContain('zoomScaleNormal="80"');
  expect(second).toContain('zoomScale="125"');
  expect(second).toContain('zoomScaleNormal="125"');
  expect(third).toContain("<sheetView ");
  expect(third).not.toContain("zoomScale");
  const reopened = await adapter.import(exported.bytes);
  expect(reopened.diagnostics).toEqual([]);
  expect(reopened.document.sheetOrder).toEqual(["sheet-1", "sheet-2", "sheet-3"]);
  expect(Object.keys(reopened.document.sheets)).toHaveLength(3);
  expect(reopened.document.sheets["sheet-1"].zoom).toBe(80);
  expect(reopened.document.sheets["sheet-2"].zoom).toBe(125);
  expect(reopened.document.sheets["sheet-3"]).not.toHaveProperty("zoom");
});
it.each([['zoomScale="80"', 80], ['view="pageLayout" zoomScale="60" zoomScaleNormal="85"', 85], ['', 100]] as const)(
  "exports and reimports Normal zoom from %s", async (attributes, expected) => {
    const adapter = new RuntimeWorkbookXlsxAdapter();
    const imported = await adapter.import(await fixture(`<sheetView workbookViewId="0" ${attributes}/>`));
    const exported = await adapter.export(imported.document);
    expect(exported.diagnostics).toEqual([]);
    const archive = await readOoxmlArchive(exported.bytes);
    const xml = new TextDecoder().decode(archive.parts.get("xl/worksheets/sheet1.xml"));
    if (expected === 80) {
      expect(xml).toContain('zoomScale="80"'); expect(xml).toContain('zoomScaleNormal="80"');
    } else if (expected === 85) {
      expect(xml).toContain('zoomScale="85"'); expect(xml).toContain('zoomScaleNormal="85"');
    } else expect(xml).not.toContain("zoomScale");
    expect(xml).not.toContain('view="pageLayout"');
    const reopened = await adapter.import(exported.bytes);
    expect(reopened.document.sheetOrder).toEqual(["sheet-1"]);
    expect(reopened.diagnostics).toEqual([]);
    if (expected === 100) expect(reopened.document.sheets["sheet-1"]).not.toHaveProperty("zoom");
    else expect(reopened.document.sheets["sheet-1"].zoom).toBe(expected);
  });
