import {expect, it} from "vitest";
import {createOoxmlPackage, writeOoxmlArchive} from "@msheet/ooxml";
import {encodeXlsxCoreWorkbook} from "@msheet/xlsx";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

it.each([
  ["$A:$C", 100, 26, {start: {row: 0, col: 0}, end: {row: 1048575, col: 2}}],
  ["$1:$3", 100, 26, {start: {row: 0, col: 0}, end: {row: 2, col: 16383}}],
  ["$A:$AD", 100, 30, {start: {row: 0, col: 0}, end: {row: 1048575, col: 29}}],
  ["$A$1:$C$1048576", 100, 26, {start: {row: 0, col: 0}, end: {row: 1048575, col: 2}}],
] as const)("retains %s without growing its whole axis and roundtrips", async (expression, rows, cols, area) => {
  const pkg = encodeXlsxCoreWorkbook({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
    styles: [{}], sheets: [{name: "Sheet1", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      columns: [], rows: [], cells: [{row: 0, col: 0, value: {kind: "number", value: 1}}, {row: 2, col: 2, value: {kind: "number", value: 3}}], merges: []}]});
  const parts = new Map(pkg.parts), path = "xl/workbook.xml";
  parts.set(path, new TextEncoder().encode(new TextDecoder().decode(parts.get(path)).replace("</workbook>",
    `<definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">Sheet1!${expression}</definedName></definedNames></workbook>`)));
  const imported = await parseRuntimeXlsxWorkbook(await writeOoxmlArchive(createOoxmlPackage(parts)));
  expect(imported.warnings).toEqual([]);
  const sheet = imported.document.sheets["sheet-1"];
  expect([sheet.gridRows, sheet.gridCols]).toEqual([rows, cols]);
  expect(sheet.printSettings?.printArea).toEqual([area]);
  const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {expect(loaded.runtime.snapshot().document()).toEqual(imported.document);} finally {loaded.runtime.dispose();}
  const exported = await serializeRuntimeXlsxWorkbook(imported.document), reopened = await parseRuntimeXlsxWorkbook(exported.bytes);
  expect(exported.warnings).toEqual([]); expect(reopened.warnings).toEqual([]);
  expect(reopened.document.sheets["sheet-1"].printSettings).toEqual(sheet.printSettings);
  expect([reopened.document.sheets["sheet-1"].gridRows, reopened.document.sheets["sheet-1"].gridCols]).toEqual([rows, cols]);
});
