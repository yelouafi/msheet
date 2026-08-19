import { describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import { workbookXlsxAdapter } from "../index";

describe("WorkbookXlsxAdapter", () => {
  it("bridges bytes and the canonical workbook document", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "adapter");

    const exported = await workbookXlsxAdapter.export(engine.createWorkbookDocument());
    const imported = await workbookXlsxAdapter.import(exported.bytes);

    expect(imported.document.sheets[imported.document.sheetOrder[0]!]!.cells["0,0"]?.input)
      .toBe("adapter");
    expect(imported.diagnostics).toEqual([]);
  });
});
