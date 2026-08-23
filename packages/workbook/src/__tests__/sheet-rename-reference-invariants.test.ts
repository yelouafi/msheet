import { describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "../SpreadsheetEngine";

describe("sheet rename reference invariants", () => {
  it("rewrites sheet-qualified conditional-format formulas", () => {
    const engine = new SpreadsheetEngine({
      persistence: null,
      rows: 10,
      cols: 10,
    });
    const sourceSheetId = engine.getState().sheetOrder[0]!;
    const reportSheetId = engine.addSheet();

    expect(engine.renameSheet(sourceSheetId, "Inputs")).toBe(true);
    expect(engine.addConditionalFormatRule(reportSheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      condition: { type: "formula", formula: "=Inputs!A1>0" },
      format: { bgColor: "#dcfce7" },
    })).not.toBeNull();

    expect(engine.renameSheet(sourceSheetId, "Input Data")).toBe(true);

    expect(engine.getState().sheets[reportSheetId]?.conditionalFormats?.[0]?.condition).toEqual({
      type: "formula",
      formula: "='Input Data'!A1>0",
    });
  });

  it("rewrites durable table formulas used by existing and future rows", () => {
    let engine = new SpreadsheetEngine({
      persistence: null,
      rows: 10,
      cols: 10,
    });
    const sourceSheetId = engine.getState().sheetOrder[0]!;
    const tableSheetId = engine.addSheet();
    expect(engine.renameSheet(sourceSheetId, "Inputs")).toBe(true);
    engine.setCellInput(sourceSheetId, 0, 0, "10");
    engine.setCellInput(tableSheetId, 0, 0, "Item");
    engine.setCellInput(tableSheetId, 0, 1, "Derived");
    engine.setCellInput(tableSheetId, 1, 0, "One");
    engine.setCellInput(tableSheetId, 2, 0, "Two");
    const table = engine.createTable({
      end: { row: 2, col: 1 },
      hasHeaders: true,
      name: "RenameTable",
      sheetId: tableSheetId,
      start: { row: 0, col: 0 },
    });
    if (!table) throw new Error("Expected table creation.");
    engine.setCellInput(tableSheetId, 1, 1, "=Inputs!$A$1");
    const document = engine.createWorkbookDocument();
    const durableColumn = document.tables![table.id]!.columns[1]!;
    durableColumn.total = {
      customFormula: "=Inputs!$A$1",
      function: "sum",
    };
    engine = SpreadsheetEngine.fromDocument(document, { persistence: null });

    expect(engine.getCellData(tableSheetId, 1, 1)?.input).toBe("=Inputs!$A$1");
    expect(engine.getCellData(tableSheetId, 2, 1)?.input).toBe("=Inputs!$A$1");
    expect(engine.getTable(table.id)?.columns[1]).toMatchObject({
      calculatedFormula: "=Inputs!$A$1",
      total: { customFormula: "=Inputs!$A$1" },
    });

    expect(engine.renameSheet(sourceSheetId, "Input Data")).toBe(true);
    expect(engine.getCellData(tableSheetId, 1, 1)?.input).toBe("='Input Data'!$A$1");
    expect(engine.getCellData(tableSheetId, 2, 1)?.input).toBe("='Input Data'!$A$1");
    expect(engine.getTable(table.id)?.columns[1]).toMatchObject({
      calculatedFormula: "='Input Data'!$A$1",
      total: { customFormula: "='Input Data'!$A$1" },
    });

    engine.setCellInput(tableSheetId, 3, 0, "Three");
    expect(engine.getTable(table.id)?.range.end).toEqual({ row: 3, col: 1 });
    expect(engine.getCellData(tableSheetId, 3, 1)?.input).toBe("='Input Data'!$A$1");
  });
});
