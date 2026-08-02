import { beforeEach, describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";

describe("print session", () => {
  let engine: SpreadsheetEngine;
  let session: SpreadsheetSession;
  let sheetId: string;

  beforeEach(() => {
    engine = new SpreadsheetEngine({ persistence: null, rows: 30, cols: 12 });
    session = new SpreadsheetSession(engine);
    sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 0, 0, "Heading");
    engine.setCellInput(sheetId, 3, 2, "25");
  });

  it("builds semantic read models for selection, active-sheet, and workbook scopes", () => {
    session.selection.setRange({ row: 2, col: 1 }, { row: 4, col: 3 });
    session.printing.setScope("selection");
    expect(session.printing.getReadModel()).toMatchObject({
      scope: "selection",
      sheets: [{
        sheetId,
        regions: [{ topLeft: { row: 2, col: 1 }, bottomRight: { row: 4, col: 3 } }],
        cells: [{ row: 3, col: 2, text: "25", textAlign: "right" }],
      }],
    });

    session.printing.setScope("active-sheet");
    expect(session.printing.getReadModel().sheets[0]?.regions).toEqual([{
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 2 },
    }]);

    const secondSheetId = session.sheets.addSheet();
    engine.setCellInput(secondSheetId, 1, 1, "Second");
    session.printing.setScope("workbook");
    expect(session.printing.getReadModel().sheets.map((sheet) => sheet.sheetId)).toEqual([
      sheetId,
      secondSheetId,
    ]);
  });

  it("updates durable settings through one undoable session command", () => {
    expect(session.printing.dispatch({
      kind: "setActiveSheetPrintSettings",
      settings: {
        orientation: "landscape",
        scaling: { kind: "fit-page" },
        printHeadings: true,
      },
    })).toBe(true);
    expect(engine.getWorksheetPrintSettings(sheetId)).toMatchObject({
      orientation: "landscape",
      scaling: { kind: "fit-page" },
      printHeadings: true,
    });
    session.undo();
    expect(engine.getWorksheetPrintSettings(sheetId)).toMatchObject({
      orientation: "portrait",
      scaling: { kind: "actual" },
      printHeadings: false,
    });
  });

  it("sets, applies, clears, and restores a durable print area", () => {
    session.selection.setRange({ row: 1, col: 1 }, { row: 4, col: 3 });
    expect(session.printing.dispatch({ kind: "setPrintAreaFromSelection" })).toBe(true);
    expect(session.printing.getReadModel().activeSheetPrintArea).toMatchObject({
      rangeText: "B2:D5",
      clear: { enabled: true },
    });
    expect(session.printing.getReadModel().sheets[0]?.regions).toEqual([{
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 4, col: 3 },
    }]);
    expect(session.printing.getReadModel().sheets[0]?.cells).toEqual([
      expect.objectContaining({ row: 3, col: 2, text: "25" }),
    ]);

    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
    session.printing.setScope("selection");
    expect(session.printing.getReadModel().sheets[0]?.regions).toEqual([{
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 0, col: 0 },
    }]);

    session.printing.setScope("active-sheet");
    expect(session.printing.dispatch({ kind: "clearPrintArea" })).toBe(true);
    expect(session.printing.getReadModel().activeSheetPrintArea.rangeText).toBe("");
    expect(session.printing.getReadModel().sheets[0]?.regions).toEqual([{
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 2 },
    }]);
    session.undo();
    expect(engine.getWorksheetPrintSettings(sheetId)?.printArea).toEqual([
      { start: { row: 1, col: 1 }, end: { row: 4, col: 3 } },
    ]);
  });

  it("omits hidden and filtered content from the print read model", () => {
    engine.hideRows(sheetId, 3, 3);
    expect(session.printing.getReadModel().sheets[0]?.cells).toEqual([
      expect.objectContaining({ row: 0, col: 0, text: "Heading" }),
    ]);
  });
});
