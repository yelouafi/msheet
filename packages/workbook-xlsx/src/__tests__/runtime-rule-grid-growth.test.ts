import {expect, it} from "vitest";
import {createOoxmlPackage, readOoxmlArchive, writeOoxmlArchive} from "@msheet/ooxml";
import {encodeXlsxCoreWorkbook} from "@msheet/xlsx";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

const sheetId = "sheet-1", path = "xl/worksheets/sheet1.xml";
async function stripped(input: Uint8Array) {
  const archive = await readOoxmlArchive(input), parts = new Map(archive.parts);
  parts.set(path, new TextEncoder().encode(new TextDecoder().decode(parts.get(path))
    .replace(/<conditionalFormatting\b[\s\S]*?<\/conditionalFormatting>/g, "")
    .replace(/<dataValidations\b[\s\S]*?<\/dataValidations>/g, "")));
  return writeOoxmlArchive(createOoxmlPackage(parts));
}
async function fixture(cf: string[], dv: string[] = []) {
  const pkg = encodeXlsxCoreWorkbook({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
    styles: [{}], sheets: [{name: "Sheet1", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      columns: [], rows: [], cells: [], merges: []}]});
  const parts = new Map(pkg.parts);
  const rules = cf.map((sqref, i) => `<conditionalFormatting sqref="${sqref}"><cfRule type="expression" priority="${i + 1}"><formula>1&gt;0</formula></cfRule></conditionalFormatting>`).join("")
    + (dv.length ? `<dataValidations count="${dv.length}">${dv.map(sqref => `<dataValidation type="custom" sqref="${sqref}"><formula1>1&gt;0</formula1></dataValidation>`).join("")}</dataValidations>` : "");
  parts.set(path, new TextEncoder().encode(new TextDecoder().decode(parts.get(path)).replace("</worksheet>", rules + "</worksheet>")));
  return writeOoxmlArchive(createOoxmlPackage(parts));
}
it.each([undefined, 200000])("G1 deleted-row whole CF roundtrip matches stripped grid (reads=%s)", async maxCellReads => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  try {
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 6}, end: {row: 1048575, col: 6}}], condition: {type: "formula", formula: "=G2>5"}, format: {bold: true},
    }})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 2, count: 1})).status).toBe("committed");
    const before = runtime.snapshot(), exported = await serializeRuntimeXlsxWorkbook(before.document());
    const options = {calculationLimits: {maxCellReads}};
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes, options), baseline = await parseRuntimeXlsxWorkbook(await stripped(exported.bytes), options);
    expect(imported.document.sheets[sheetId].conditionalFormats).toHaveLength(2);
    expect(imported.document.sheets[sheetId].gridRows).toBe(100);
    expect(imported.document.sheets[sheetId].gridRows).toBe(baseline.document.sheets[sheetId].gridRows);
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("G6 deleted-column row CF roundtrip matches stripped grid", async () => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  try {
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 4, col: 0}, end: {row: 4, col: 16383}}], condition: {type: "formula", formula: "=B5>0"}, format: {italic: true},
    }})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "delete", index: 2, count: 1})).status).toBe("committed");
    const before = runtime.snapshot(), exported = await serializeRuntimeXlsxWorkbook(before.document());
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes), baseline = await parseRuntimeXlsxWorkbook(await stripped(exported.bytes));
    const sheet = imported.document.sheets[sheetId];
    expect(sheet.conditionalFormats).toHaveLength(2);
    expect(sheet.gridCols).toBe(26);
    expect(sheet.gridCols).toBe(baseline.document.sheets[sheetId].gridCols);
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it.each([
  {name: "G2 connects touching fragments across rules", cf: ["C1:C3 C5:C1048574", "C4", "C1048575:C1048576"], dv: [], grid: [100, 26]},
  {name: "G3 retains finite disconnected growth", cf: ["C1:C3 C5:C500"], dv: [], grid: [500, 26]},
  {name: "G4 connects CF and DV coverage", cf: ["C1:C500"], dv: ["C501:C1048576"], grid: [100, 26]},
  {name: "G5 keeps different cross spans separate", cf: ["C:D", "C1:C500"], dv: [], grid: [500, 26]},
  {name: "G6 connects column fragments across rules", cf: ["A5 C5:XFC5", "B5 XFD5"], dv: [], grid: [100, 26]},
  {name: "retains finite cross-axis extent", cf: ["AE1:AE500"], dv: ["AE501:AE1048576"], grid: [100, 31]},
  {name: "merges overlapping intervals", cf: ["C1:C500", "C400:C1048576"], dv: [], grid: [100, 26]},
  {name: "keeps disconnected finite component beside edge component", cf: ["C1:C500 C502:C1048576"], dv: [], grid: [500, 26]},
])("$name", async ({cf, dv, grid}) => {
  const input = await fixture(cf, dv), imported = await parseRuntimeXlsxWorkbook(input);
  const baseline = await parseRuntimeXlsxWorkbook(await stripped(input));
  const sheet = imported.document.sheets[sheetId];
  expect(sheet.conditionalFormats ?? []).toHaveLength(cf.length);
  expect(sheet.dataValidationRules ?? []).toHaveLength(dv.length);
  expect([sheet.gridRows, sheet.gridCols]).toEqual(grid);
  expect([baseline.document.sheets[sheetId].gridRows, baseline.document.sheets[sheetId].gridCols]).toEqual([100, 26]);
  if (grid[0] === 100) expect(sheet.gridRows).toBe(baseline.document.sheets[sheetId].gridRows);
  if (grid[1] === 26) expect(sheet.gridCols).toBe(baseline.document.sheets[sheetId].gridCols);
});
it.each(["I1", "P1"])("G2 Excel %s matches stripped grid", async name => {
  const module = "node:fs/promises", {readFile} = await import(module);
  const input = new Uint8Array(await readFile(new URL(`../../test-data/whole-rule-ranges/${name}.xlsx`, import.meta.url)));
  const imported = await parseRuntimeXlsxWorkbook(input), baseline = await parseRuntimeXlsxWorkbook(await stripped(input));
  const sheet = imported.document.sheets[sheetId];
  expect(sheet.conditionalFormats).toHaveLength(2);
  expect([sheet.gridRows, sheet.gridCols]).toEqual([100, 26]);
  expect([sheet.gridRows, sheet.gridCols]).toEqual([baseline.document.sheets[sheetId].gridRows, baseline.document.sheets[sheetId].gridCols]);
});
