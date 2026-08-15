import { describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";

function createHarness(rows = 20, cols = 10) {
  const engine = new SpreadsheetEngine({
    persistence: null,
    rows,
    cols,
  });
  const session = new SpreadsheetSession(engine);
  return { engine, session };
}

describe("SpreadsheetSession delimited text", () => {
  it("imports parsed rows into a new active sheet named from the source", () => {
    const { engine, session } = createHarness();

    const result = session.delimitedText.importRows({
      sheetName: "Sales Q1",
      rows: [
        ["Product", "Qty", ""],
        ["Tea", "3", ""],
        ["Coffee", "5", "west"],
      ],
    });

    expect(result).toMatchObject({
      columnCount: 3,
      rowCount: 3,
      sheetName: "Sales Q1",
      truncated: false,
      writtenCellCount: 7,
    });
    expect(session.getState().activeSheetId).toBe(result.sheetId);
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(engine.getSheet(result.sheetId)?.name).toBe("Sales Q1");
    expect(engine.getCellData(result.sheetId, 0, 0)?.input).toBe("Product");
    expect(engine.getCellData(result.sheetId, 1, 1)?.input).toBe("3");
    expect(engine.getCellData(result.sheetId, 2, 2)?.input).toBe("west");
    expect(engine.getCellData(result.sheetId, 0, 2)).toBeUndefined();
  });

  it("chooses a unique sheet name when the imported file name collides", () => {
    const { engine, session } = createHarness();

    const result = session.delimitedText.importRows({
      sheetName: "Sheet1",
      rows: [["A"]],
    });

    expect(engine.getSheet(result.sheetId)?.name).toBe("Sheet1 2");
  });

  it("expands the workbook grid to import all parsed rows and columns", () => {
    const { engine, session } = createHarness(2, 2);

    const result = session.delimitedText.importRows({
      sheetName: "Wide Data",
      rows: [
        ["A1", "B1", "C1"],
        ["A2", "B2", "C2"],
        ["A3", "B3", "C3"],
      ],
    });

    expect(result).toMatchObject({
      columnCount: 3,
      rowCount: 3,
      truncated: false,
      writtenCellCount: 9,
    });
    expect(engine.getState().config).toEqual({ rows: 3, cols: 3 });
    expect(engine.getCellData(result.sheetId, 2, 2)?.input).toBe("C3");
  });

  it("exports the active sheet used range as displayed values, not formulas", () => {
    const { engine, session } = createHarness();
    const sheetId = session.getState().activeSheetId;

    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "=A1*2");
    engine.setCellInput(sheetId, 1, 0, "hello, \"world\"");

    expect(session.delimitedText.exportActiveSheet({ delimiter: "," })).toEqual({
      sheetId,
      sheetName: "Sheet1",
      text: "10,20\n\"hello, \"\"world\"\"\",",
    });
  });

  it("exports an empty active sheet as an empty deterministic text file", () => {
    const { session } = createHarness();
    const sheetId = session.getState().activeSheetId;

    expect(session.delimitedText.exportActiveSheet({ delimiter: "\t" })).toEqual({
      sheetId,
      sheetName: "Sheet1",
      text: "",
    });
  });
});
