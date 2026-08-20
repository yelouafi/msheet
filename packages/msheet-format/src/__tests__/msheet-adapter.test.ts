import { describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import { msheetFormatAdapter } from "../index";

describe("MsheetFormatAdapter", () => {
  it("losslessly bridges UTF-8 bytes and the canonical workbook document", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "native adapter");
    engine.setCellHyperlink(sheetId, 0, 0, {
      kind: "external",
      target: "https://example.com/docs",
      display: "Documentation",
      tooltip: "Open docs",
    });
    const source = engine.createWorkbookDocument();

    const exported = await msheetFormatAdapter.export(source);
    const imported = await msheetFormatAdapter.import(exported.bytes);

    expect(imported.document).toEqual(source);
    expect(imported.diagnostics).toEqual([]);
  });
});
