import { describe, expect, it } from "vitest";
import {
  parseXlsxWorkbook,
  SpreadsheetEngine,
  XLSX_WORKBOOK_EXTENSION,
  XLSX_WORKBOOK_MIME_TYPE,
} from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";

describe("XLSX workbook session facet", () => {
  it("exports the current workbook through an asynchronous semantic session API", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 0, 0, "XLSX value");

    const exported = await session.xlsxWorkbook.createExport();
    const parsed = await parseXlsxWorkbook(exported.bytes);
    const importedSheetId = parsed.state.sheetOrder[0]!;

    expect(exported.extension).toBe(XLSX_WORKBOOK_EXTENSION);
    expect(exported.mimeType).toBe(XLSX_WORKBOOK_MIME_TYPE);
    expect(parsed.state.sheets[importedSheetId]!.cells["0,0"]?.input).toBe("XLSX value");
  });
});
