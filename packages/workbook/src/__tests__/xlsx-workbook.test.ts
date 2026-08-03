import ExcelJS from "exceljs";
import { describe, expect, it } from "vitest";
import {
  parseXlsxWorkbook,
  serializeXlsxWorkbook,
  SpreadsheetEngine,
  XlsxWorkbookFormatError,
  type PersistedState,
} from "../index";

function restore(state: PersistedState): SpreadsheetEngine {
  return new SpreadsheetEngine({
    persistence: {
      load: () => state,
      save: () => {},
    },
  });
}

describe("XLSX workbook interchange", () => {
  it("round-trips the core grid baseline through real XLSX bytes", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Revenue");
    engine.setCellInput(sheetId, 1, 0, "12.5");
    engine.setCellInput(sheetId, 2, 0, "7.5");
    engine.setCellInput(sheetId, 3, 0, "=SUM(A2:A3)");
    engine.formatCells(sheetId, [{ row: 0, col: 0 }], {
      bold: true,
      bgColor: "#dcfce7",
      textColor: "#166534",
      align: "center",
      verticalAlign: "middle",
      wrapStyle: "wrap",
    });
    engine.formatCells(sheetId, [{ row: 1, col: 0 }, { row: 2, col: 0 }], {
      displayFormat: "$#,##0.00",
    });
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 0, col: 1 },
    });
    engine.setColumnWidth(sheetId, 0, 168);
    engine.setRowHeight(sheetId, 0, 36);
    engine.hideRows(sheetId, 4);
    engine.hideColumns(sheetId, 3);
    engine.setFreezePanes(sheetId, 1, 1);

    const exported = await serializeXlsxWorkbook(engine.createPersistedState());
    const parsed = await parseXlsxWorkbook(exported.bytes);
    const restored = restore(parsed.state);
    const restoredId = restored.getState().sheetOrder[0]!;
    const sheet = restored.getSheet(restoredId)!;

    expect(exported.bytes.slice(0, 2)).toEqual(Uint8Array.from([0x50, 0x4b]));
    expect(restored.getCellData(restoredId, 0, 0)).toMatchObject({
      input: "Revenue",
      format: {
        align: "center",
        bgColor: "#dcfce7",
        bold: true,
        textColor: "#166534",
        verticalAlign: "middle",
        wrapStyle: "wrap",
      },
    });
    expect(restored.getCellData(restoredId, 1, 0)).toMatchObject({
      input: "12.5",
      value: { kind: "number", value: 12.5 },
      format: { displayFormat: "$#,##0.00" },
    });
    expect(restored.getCellData(restoredId, 3, 0)).toMatchObject({
      input: "=SUM(A2:A3)",
      value: { kind: "number", value: 20 },
    });
    expect(sheet.merges["0,0"]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 0, col: 1 },
    });
    expect(sheet.columnWidths[0]).toBeCloseTo(168, 0);
    expect(sheet.rowHeights[0]).toBeCloseTo(36, 0);
    expect(sheet.hiddenRows?.[4]).toBe(true);
    expect(sheet.hiddenColumns?.[3]).toBe(true);
    expect(sheet.frozenRows).toBe(1);
    expect(sheet.frozenColumns).toBe(1);
    expect(parsed.warnings.map((warning) => warning.code)).toContain("dimensions-approximated");
  });

  it("imports Excel-authored values and reports unsupported semantics", async () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet("Imported");
    worksheet.getCell("A1").value = "Name";
    worksheet.getCell("A1").font = { bold: true };
    worksheet.getCell("A2").value = { text: "OpenAI", hyperlink: "https://openai.com" };
    worksheet.getCell("A2").note = "A durable note";
    worksheet.getCell("B2").value = 25;
    worksheet.getCell("C2").value = { formula: "B2*2", result: 50 };
    worksheet.getCell("B2").dataValidation = {
      type: "whole",
      operator: "greaterThan",
      formulae: [0],
    };
    worksheet.getColumn(2).width = 18;
    worksheet.getRow(2).height = 30;
    worksheet.mergeCells("A3:C3");
    workbook.definedNames.add("Imported!$A$1:$C$3", "ImportArea");

    const parsed = await parseXlsxWorkbook(
      Uint8Array.from(await workbook.xlsx.writeBuffer() as unknown as Uint8Array),
    );
    const restored = restore(parsed.state);
    const sheetId = restored.getState().sheetOrder[0]!;
    const warningCodes = parsed.warnings.map((warning) => warning.code);

    expect(restored.getCellData(sheetId, 0, 0)).toMatchObject({
      input: "Name",
      format: { bold: true },
    });
    expect(restored.getCellData(sheetId, 1, 0)?.input).toBe("OpenAI");
    expect(restored.getCellData(sheetId, 1, 2)).toMatchObject({
      input: "=B2*2",
      value: { kind: "number", value: 50 },
    });
    expect(warningCodes).toEqual(expect.arrayContaining([
      "data-validation",
      "dimensions-approximated",
      "hyperlinks",
      "named-ranges",
      "notes",
    ]));
  });

  it("warns before flattening unsupported msheet workbook features", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Header");
    engine.setCellInput(sheetId, 1, 0, "Value");
    engine.defineNamedRange("Data", {
      sheetId,
      start: { row: 0, col: 0 },
      end: { row: 1, col: 0 },
    });
    engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 0 },
    });
    engine.setWorksheetPrintSettings(sheetId, { orientation: "landscape" });

    const exported = await serializeXlsxWorkbook(engine.createPersistedState());

    expect(exported.warnings.map((warning) => warning.code)).toEqual(expect.arrayContaining([
      "named-ranges",
      "print-settings",
      "tables-and-filters",
    ]));
  });

  it("rejects invalid or oversized input with typed errors", async () => {
    await expect(parseXlsxWorkbook(new Uint8Array())).rejects.toMatchObject({
      code: "invalid-file",
    });
    await expect(parseXlsxWorkbook(new TextEncoder().encode("not a zip"))).rejects
      .toBeInstanceOf(XlsxWorkbookFormatError);
    await expect(parseXlsxWorkbook(new Uint8Array(50 * 1024 * 1024 + 1))).rejects
      .toMatchObject({ code: "file-too-large" });
  });
});
