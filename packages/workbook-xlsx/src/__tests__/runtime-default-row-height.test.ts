import {createOoxmlPackage, readOoxmlArchive, writeOoxmlArchive} from "@msheet/ooxml";
import {encodeXlsxCoreWorkbook} from "@msheet/xlsx";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {expect, it} from "vitest";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

async function source(attributes: string, explicitDimensions = false) {
  const pkg = encodeXlsxCoreWorkbook({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
    styles: [{}], sheets: [{name: "Heights", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      columns: explicitDimensions ? [{min: 0, max: 0, width: 10}] : [],
      rows: explicitDimensions ? [{index: 2, height: 30}] : [], cells: [], merges: []}]});
  const parts = new Map(pkg.parts);
  const xml = new TextDecoder().decode(parts.get("xl/worksheets/sheet1.xml"));
  parts.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(xml.replace("<sheetData", `<sheetFormatPr ${attributes}/><sheetData`)));
  return writeOoxmlArchive(createOoxmlPackage(parts));
}

const approximation = {severity: "warning", code: "dimensions-approximated", sheetName: "Heights",
  message: "Excel column widths and row heights are converted approximately."};

it.each([
  ["11.25", 15], ["12", 16], ["12.75", 17], ["18", 24],
])("round-trips %spt exactly through the runtime adapter", async (points, pixels) => {
  const adapter = new RuntimeWorkbookXlsxAdapter();
  const imported = await adapter.import(await source(`defaultRowHeight="${points}"`));
  expect(imported.document.sheetOrder).toEqual(["sheet-1"]);
  expect(imported.document.sheets["sheet-1"].defaultRowHeight).toBe(pixels);
  expect(imported.document.sheets["sheet-1"].rowHeights).toEqual({});
  expect(imported.diagnostics).toEqual([]);
  const exported = await adapter.export(imported.document);
  expect(exported.diagnostics).toEqual([]);
  const archive = await readOoxmlArchive(exported.bytes);
  expect(new TextDecoder().decode(archive.parts.get("xl/worksheets/sheet1.xml")))
    .toContain(`<sheetFormatPr customHeight="1" defaultRowHeight="${points}"/>`);
  const reopened = await adapter.import(exported.bytes);
  expect(reopened.document.sheets["sheet-1"].defaultRowHeight).toBe(pixels);
  expect(reopened.document.sheets["sheet-1"].rowHeights).toEqual({});
  expect(reopened.diagnostics).toEqual([]);
});

it.each(['', ' customHeight="0"', ' customHeight="1"'])("honours the stored default regardless of customHeight%s and preserves explicit rows", async flag => {
  const adapter = new RuntimeWorkbookXlsxAdapter();
  const imported = await adapter.import(await source(`defaultRowHeight="12.75"${flag}`, true));
  expect(imported.document.sheets["sheet-1"].defaultRowHeight).toBe(17);
  expect(imported.document.sheets["sheet-1"].rowHeights).toEqual({2: 40});
  expect(imported.diagnostics).toEqual([approximation]);
  const exported = await adapter.export(imported.document);
  expect(exported.diagnostics).toEqual([approximation]);
  const reopened = await adapter.import(exported.bytes);
  expect(reopened.document.sheets["sheet-1"].defaultRowHeight).toBe(17);
  expect(reopened.document.sheets["sheet-1"].rowHeights).toEqual({2: 40});
  expect(reopened.diagnostics).toEqual([approximation]);
});

it.each([["12.8", 17], ["0", 4], ["1.5", 4]])("reports rounding or clamping %spt once per sheet", async (points, pixels) => {
  const adapter = new RuntimeWorkbookXlsxAdapter();
  const withoutDimensions = await adapter.import(await source(`defaultRowHeight="${points}"`));
  expect(withoutDimensions.document.sheets["sheet-1"].defaultRowHeight).toBe(pixels);
  expect(withoutDimensions.document.sheets["sheet-1"].rowHeights).toEqual({});
  expect(withoutDimensions.diagnostics).toEqual([approximation]);
  const imported = await adapter.import(await source(`defaultRowHeight="${points}"`, true));
  expect(imported.document.sheets["sheet-1"].defaultRowHeight).toBe(pixels);
  expect(imported.document.sheets["sheet-1"].rowHeights).toEqual({2: 40});
  expect(imported.diagnostics).toEqual([approximation]);
});

it.each(['defaultRowHeight="12.75" ', ''])("reports zeroHeight as a loss without hiding default rows: %s", async height => {
  const adapter = new RuntimeWorkbookXlsxAdapter();
  const imported = await adapter.import(await source(`${height}zeroHeight="1"`));
  if (height) expect(imported.document.sheets["sheet-1"].defaultRowHeight).toBe(17);
  else expect(imported.document.sheets["sheet-1"]).not.toHaveProperty("defaultRowHeight");
  expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({});
  expect(imported.diagnostics).toEqual([{severity: "warning", code: "default-hidden-rows", sheetName: "Heights",
    message: "Rows hidden by default (sheetFormatPr zeroHeight) are not supported; default rows remain visible."}]);
  const exported = await adapter.export(imported.document);
  const reopened = await adapter.import(exported.bytes);
  expect(reopened.document.sheets["sheet-1"].hiddenRows).toEqual({});
  expect(reopened.diagnostics).toEqual([]);
});

it("imports zeroHeight=0 with a 17px default, visible rows and no diagnostics", async () => {
  const adapter = new RuntimeWorkbookXlsxAdapter();
  const imported = await adapter.import(await source('defaultRowHeight="12.75" zeroHeight="0"'));
  expect(imported.document.sheetOrder).toEqual(["sheet-1"]);
  expect(imported.document.sheets["sheet-1"].defaultRowHeight).toBe(17);
  expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({});
  expect(imported.diagnostics).toEqual([]);
});

it("exports and reopens each sheet's own default in a three-sheet workbook", async () => {
  const baseSheet = {visibility: "visible" as const, showGridlines: true, frozenRows: 0, frozenColumns: 0,
    columns: [], rows: [], cells: [], merges: []};
  const bytes = await writeOoxmlArchive(encodeXlsxCoreWorkbook({dateSystem: "1900", calculationMode: "automatic",
    fullCalculationOnLoad: true, styles: [{}], sheets: [
      {...baseSheet, name: "Seventeen", defaultRowHeight: 12.75},
      {...baseSheet, name: "Forty", defaultRowHeight: 30},
      {...baseSheet, name: "Absent"},
    ]}));
  const adapter = new RuntimeWorkbookXlsxAdapter();
  const imported = await adapter.import(bytes);
  expect(imported.document.sheetOrder).toEqual(["sheet-1", "sheet-2", "sheet-3"]);
  expect(Object.keys(imported.document.sheets)).toEqual(["sheet-1", "sheet-2", "sheet-3"]);
  expect(imported.document.sheets["sheet-1"].defaultRowHeight).toBe(17);
  expect(imported.document.sheets["sheet-2"].defaultRowHeight).toBe(40);
  expect(imported.document.sheets["sheet-3"]).not.toHaveProperty("defaultRowHeight");
  expect(imported.diagnostics).toEqual([]);
  const exported = await adapter.export(imported.document);
  expect(exported.diagnostics).toEqual([]);
  const archive = await readOoxmlArchive(exported.bytes);
  const formats = ["xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml", "xl/worksheets/sheet3.xml"]
    .map(path => new TextDecoder().decode(archive.parts.get(path)).match(/<sheetFormatPr\b[^>]*\/>/g));
  expect(formats).toEqual([
    ['<sheetFormatPr customHeight="1" defaultRowHeight="12.75"/>'],
    ['<sheetFormatPr customHeight="1" defaultRowHeight="30"/>'],
    null,
  ]);
  const reopened = await adapter.import(exported.bytes);
  expect(reopened.document.sheetOrder).toEqual(["sheet-1", "sheet-2", "sheet-3"]);
  expect(Object.keys(reopened.document.sheets)).toEqual(["sheet-1", "sheet-2", "sheet-3"]);
  expect(reopened.document.sheets["sheet-1"].defaultRowHeight).toBe(17);
  expect(reopened.document.sheets["sheet-2"].defaultRowHeight).toBe(40);
  expect(reopened.document.sheets["sheet-3"]).not.toHaveProperty("defaultRowHeight");
  expect(reopened.diagnostics).toEqual([]);
});

it("keeps the absent default absent when exporting a new native sheet", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    const adapter = new RuntimeWorkbookXlsxAdapter(), exported = await adapter.export(runtime.snapshot().document());
    const archive = await readOoxmlArchive(exported.bytes);
    expect(new TextDecoder().decode(archive.parts.get("xl/worksheets/sheet1.xml"))).not.toContain("sheetFormatPr");
    const reopened = await adapter.import(exported.bytes);
    expect(reopened.document.sheets["sheet-1"]).not.toHaveProperty("defaultRowHeight");
    expect(reopened.diagnostics).toEqual([]);
  } finally {runtime.dispose();}
});
