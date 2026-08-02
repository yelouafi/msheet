import { describe, expect, it } from "vitest";
import {
  NATIVE_WORKBOOK_EXTENSION,
  NATIVE_WORKBOOK_MIME_TYPE,
  parseNativeWorkbook,
  SpreadsheetEngine,
} from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";

describe("native workbook session facet", () => {
  it("exports the current workbook through a semantic session API", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 0, 0, "Native value");

    const exported = session.nativeWorkbook.createExport();

    expect(exported.extension).toBe(NATIVE_WORKBOOK_EXTENSION);
    expect(exported.mimeType).toBe(NATIVE_WORKBOOK_MIME_TYPE);
    expect(parseNativeWorkbook(exported.text).state.sheets[sheetId]!.cells["0,0"]?.input)
      .toBe("Native value");
  });
});
