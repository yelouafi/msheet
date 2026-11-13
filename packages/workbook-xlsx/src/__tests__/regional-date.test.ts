import {expect, it} from "vitest";
import {createOoxmlPackage, writeOoxmlArchive} from "@msheet/ooxml";
import {encodeXlsxCoreWorkbook, readXlsx, type XlsxCoreWorkbookRecord} from "@msheet/xlsx";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {formatCellDisplayValue} from "@msheet/formula/display-format";
import {importNumberFormat, exportNumberFormat} from "../xlsx-codec-number-formats";

it("normalizes custom regional codes case-insensitively without regionalizing the long-year custom code", () => {
  expect(importNumberFormat("M/D/YY", undefined)).toBe("m/d/yy");
  expect(importNumberFormat("M/D/YY H:MM", undefined)).toBe("m/d/yy h:mm");
  expect(importNumberFormat("m/d/yyyy", undefined)).toBe("m/d/yyyy");
  expect(exportNumberFormat("M/D/YY")).toEqual({numberFormat: "m/d/yy", numberFormatId: 14});
  expect(exportNumberFormat("M/D/YY H:MM")).toEqual({numberFormat: "m/d/yy h:mm", numberFormatId: 22});
  expect(exportNumberFormat("m/d/yyyy")).toEqual({numberFormat: "m/d/yyyy"});
});

it("imports generated custom regional codes as built-ins and keeps custom m/d/yyyy distinct", async () => {
  const core: XlsxCoreWorkbookRecord = {dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
    styles: [{}, {numberFormat: "M/D/YY"}, {numberFormat: "M/D/YY H:MM"}, {numberFormat: "m/d/yyyy"}],
    sheets: [{name: "Dates", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0, columns: [], rows: [], merges: [],
      cells: [1, 2, 3].map((styleIndex, row) => ({row, col: 0, styleIndex, value: {kind: "number" as const, value: 45293.5625}}))}]};
  const bytes = await writeOoxmlArchive(createOoxmlPackage(encodeXlsxCoreWorkbook(core).parts));
  const adapter = new RuntimeWorkbookXlsxAdapter({}), imported = await adapter.import(bytes);
  expect(imported.diagnostics).toEqual([]);
  expect(imported.document.sheets["sheet-1"].cells.map(cell => cell.data.format?.displayFormat)).toEqual(["m/d/yy", "m/d/yy h:mm", "m/d/yyyy"]);
  const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const snapshot = loaded.runtime.snapshot();
    expect([0, 1, 2].map(row => {
      const {input, value, format} = snapshot.cell("sheet-1", {row, col: 0})!;
      return formatCellDisplayValue({input, value, format}, "fr-FR");
    })).toEqual(["02/01/2024", "02/01/2024 13:30", "1/2/2024"]);
    const exported = await adapter.export(snapshot.document());
    expect(exported.diagnostics).toEqual([]);
    const decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.sheets).toHaveLength(1);
    expect(decoded.workbook.sheets[0].cells).toHaveLength(3);
    expect(decoded.workbook.sheets[0].cells.map(cell => decoded.workbook.styles[cell.styleIndex!])).toEqual([
      {numberFormat: "m/d/yy", numberFormatId: 14}, {numberFormat: "m/d/yy h:mm", numberFormatId: 22}, {numberFormat: "m/d/yyyy"},
    ]);
  } finally {loaded.runtime.dispose();}
});

it("normalizes generated DXF built-in identities and uppercase custom short dates on import", async () => {
  const core: XlsxCoreWorkbookRecord = {dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
    styles: [{}], differentialStyles: [
      {numberFormatId: 14, numberFormat: "d/m/yy"},
      {numberFormatId: 22, numberFormat: "d/m/yy hh:mm"},
      {numberFormatId: 164, numberFormat: "M/D/YY"},
    ],
    sheets: [{name: "Dates", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0, columns: [], rows: [], merges: [],
      cells: [0, 1, 2].map(row => ({row, col: 0, value: {kind: "number" as const, value: 45293.5625}})),
      conditionalFormats: [0, 1, 2].map(row => ({
        ranges: [{start: {row, col: 0}, end: {row, col: 0}}], priority: row + 1, stopIfTrue: false,
        differentialStyleIndex: row, condition: {type: "formula" as const, expression: "TRUE"},
      })),
    }]};
  const encoded = encodeXlsxCoreWorkbook(core);
  expect(new TextDecoder().decode(encoded.parts.get("xl/styles.xml")).match(/<dxf>.*?<\/dxf>/g)).toEqual([
    '<dxf><numFmt formatCode="d/m/yy" numFmtId="14"/></dxf>',
    '<dxf><numFmt formatCode="d/m/yy hh:mm" numFmtId="22"/></dxf>',
    '<dxf><numFmt formatCode="M/D/YY" numFmtId="164"/></dxf>',
  ]);
  const bytes = await writeOoxmlArchive(createOoxmlPackage(encoded.parts));
  const imported = await new RuntimeWorkbookXlsxAdapter({}).import(bytes);
  expect(imported.diagnostics).toEqual([]);
  expect(imported.document.sheetOrder).toEqual(["sheet-1"]);
  const sheet = imported.document.sheets["sheet-1"];
  expect(sheet.cells).toHaveLength(3);
  expect(sheet.conditionalFormats).toHaveLength(3);
  expect(sheet.conditionalFormats?.map(rule => rule.format)).toEqual([
    {displayFormat: "m/d/yy"}, {displayFormat: "m/d/yy h:mm"}, {displayFormat: "m/d/yy"},
  ]);
  const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const snapshot = loaded.runtime.snapshot();
    expect([0, 1, 2].map(row => {
      const coord = {row, col: 0}, cell = snapshot.cell("sheet-1", coord)!;
      return formatCellDisplayValue({input: cell.input, value: cell.value,
        format: {displayFormat: snapshot.format("sheet-1", coord).format?.displayFormat}}, "fr-FR");
    })).toEqual(["02/01/2024", "02/01/2024 13:30", "02/01/2024"]);
  } finally {loaded.runtime.dispose();}
});
