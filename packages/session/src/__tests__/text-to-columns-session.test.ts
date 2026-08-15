import { describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import {
  parseTextToColumnsRow,
  SpreadsheetTextToColumnsParseError,
} from "../text-to-columns-session";
import { SpreadsheetSession } from "../SpreadsheetSession";
import { unwrapCellValue } from "./helpers/cell-values";

function setup(rows = 20, cols = 10) {
  const engine = new SpreadsheetEngine({ persistence: null, rows, cols });
  const session = new SpreadsheetSession(engine);
  const sheetId = session.getState().activeSheetId;
  return { engine, session, sheetId };
}

function value(
  engine: SpreadsheetEngine,
  sheetId: string,
  row: number,
  col: number,
) {
  return unwrapCellValue(engine.getCellData(sheetId, row, col)?.value ?? null);
}

describe("Text to Columns parsing", () => {
  it("handles consecutive delimiters, double-quoted fields, and escaped quotes", () => {
    expect(parseTextToColumnsRow('Tea,,"Rabat, Morocco","a""b"', {
      delimiter: ",",
      quote: "double",
    })).toEqual(["Tea", "", "Rabat, Morocco", 'a"b']);
  });

  it("supports a custom delimiter and single or disabled quote handling", () => {
    expect(parseTextToColumnsRow("Tea|'Rabat|Morocco'|12", {
      delimiter: "|",
      quote: "single",
    })).toEqual(["Tea", "Rabat|Morocco", "12"]);
    expect(parseTextToColumnsRow('"a,b",c', {
      delimiter: ",",
      quote: "none",
    })).toEqual(['"a', 'b"', "c"]);
  });

  it("rejects invalid delimiters and unterminated quoted fields", () => {
    expect(() => parseTextToColumnsRow("a,b", {
      delimiter: "",
      quote: "double",
    })).toThrow(SpreadsheetTextToColumnsParseError);
    expect(() => parseTextToColumnsRow('"a,b', {
      delimiter: ",",
      quote: "double",
    })).toThrow(expect.objectContaining({ code: "unterminatedQuote" }));
  });
});

describe("SpreadsheetSession Text to Columns", () => {
  it("owns dialog defaults, quote-aware preview, and destination range derivation", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, 'Tea,"Rabat, Morocco",12');
    engine.setCellInput(sheetId, 1, 0, "Coffee,Casablanca,8");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });

    expect(session.textToColumns.getReadModel()).toEqual({
      enabled: true,
      sourceRangeLabel: "A1:A2",
    });
    expect(session.textToColumns.getDialogReadModel()).toMatchObject({
      canApply: true,
      destinationRange: {
        start: { row: 0, col: 0 },
        end: { row: 1, col: 2 },
      },
      destinationRangeLabel: "Sheet1!A1:C2",
      errorCode: null,
      input: {
        allowOverwrite: false,
        delimiter: ",",
        destination: { anchor: "A1", sheetId },
        quote: "double",
      },
      overwriteCount: 0,
      preview: {
        columnCount: 3,
        rowCount: 2,
        rows: [
          ["Tea", "Rabat, Morocco", "12"],
          ["Coffee", "Casablanca", "8"],
        ],
      },
      sourceRangeLabel: "A1:A2",
    });
  });

  it("requires explicit overwrite permission and records one undoable mutation", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "Tea,12");
    engine.setCellInput(sheetId, 0, 1, "keep");
    session.selection.setActiveCell({ row: 0, col: 1 });
    session.toolbar.formatSelectedCells({ bgColor: "#ffee88", bold: true });
    session.selection.setActiveCell({ row: 0, col: 0 });
    const historyLengthBefore = session.getState().undoStack.length;

    const blocked = session.textToColumns.getDialogReadModel();
    expect(blocked).toMatchObject({
      canApply: false,
      errorCode: "overwriteRequired",
      overwriteCount: 1,
      overwriteFirstCellLabel: "B1",
    });
    expect(session.textToColumns.execute(blocked.command!)).toMatchObject({
      code: "overwriteRequired",
      ok: false,
    });

    const allowed = session.textToColumns.getDialogReadModel({ allowOverwrite: true });
    expect(allowed.canApply).toBe(true);
    expect(session.textToColumns.execute(allowed.command!)).toMatchObject({
      changedCellCount: 2,
      ok: true,
      overwriteCount: 1,
    });
    expect(value(engine, sheetId, 0, 0)).toBe("Tea");
    expect(value(engine, sheetId, 0, 1)).toBe(12);
    expect(engine.getCellData(sheetId, 0, 1)?.format).toMatchObject({
      bgColor: "#ffee88",
      bold: true,
    });
    expect(session.getState().undoStack).toHaveLength(historyLengthBefore + 1);
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 0, col: 1 },
    });

    session.undo();
    expect(value(engine, sheetId, 0, 0)).toBe("Tea,12");
    expect(value(engine, sheetId, 0, 1)).toBe("keep");
    session.redo();
    expect(value(engine, sheetId, 0, 0)).toBe("Tea");
    expect(value(engine, sheetId, 0, 1)).toBe(12);
  });

  it("writes to a selected destination sheet, clears missing fields, and recalculates", () => {
    const { engine, session, sheetId } = setup(2, 2);
    const destinationSheetId = engine.addSheet();
    engine.renameSheet(destinationSheetId, "Output");
    engine.setCellInput(sheetId, 0, 0, "2|3|4");
    engine.setCellInput(sheetId, 1, 0, "5|6");
    engine.setCellInput(destinationSheetId, 2, 3, "stale");
    engine.setCellInput(destinationSheetId, 3, 3, "stale too");
    engine.setCellInput(destinationSheetId, 0, 0, "=SUM(B3:D4)");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });

    const model = session.textToColumns.getDialogReadModel({
      allowOverwrite: true,
      delimiter: "|",
      destination: { anchor: "B3", sheetId: destinationSheetId },
      quote: "none",
    });
    expect(model.preview.rows).toEqual([["2", "3", "4"], ["5", "6"]]);
    expect(session.textToColumns.dispatch(model.command!)).toMatchObject({ ok: true });
    expect(value(engine, destinationSheetId, 2, 1)).toBe(2);
    expect(value(engine, destinationSheetId, 2, 3)).toBe(4);
    expect(value(engine, destinationSheetId, 3, 1)).toBe(5);
    expect(value(engine, destinationSheetId, 3, 2)).toBe(6);
    expect(value(engine, destinationSheetId, 3, 3)).toBeNull();
    expect(value(engine, destinationSheetId, 0, 0)).toBe(20);
    expect(session.getState()).toMatchObject({
      activeSheetId: destinationSheetId,
      selection: {
        activeCell: { row: 2, col: 1 },
        ranges: [{ start: { row: 2, col: 1 }, end: { row: 3, col: 3 } }],
      },
    });
    expect(engine.getSheetGridSize(destinationSheetId)).toEqual({ rows: 4, cols: 4 });
  });

  it("reports invalid source, delimiter, quote, merge, and destination states", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "a,b");
    engine.setCellInput(sheetId, 0, 1, "c,d");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    expect(session.textToColumns.getDialogReadModel().errorCode).toBe("multipleColumns");

    session.selection.setActiveCell({ row: 0, col: 0 });
    expect(session.textToColumns.getDialogReadModel({ delimiter: "" }).errorCode)
      .toBe("invalidDelimiter");
    expect(session.textToColumns.getDialogReadModel({ delimiter: '"' }).errorCode)
      .toBe("delimiterMatchesQuote");
    engine.setCellInput(sheetId, 0, 0, '"a,b');
    expect(session.textToColumns.getDialogReadModel().errorCode).toBe("unterminatedQuote");

    engine.setCellInput(sheetId, 0, 0, "a,b");
    expect(session.textToColumns.getDialogReadModel({
      destination: { anchor: "not-a-cell", sheetId },
    }).errorCode).toBe("invalidDestination");
    expect(engine.mergeRange(sheetId, {
      topLeft: { row: 2, col: 1 },
      bottomRight: { row: 2, col: 2 },
    })).toMatchObject({ ok: true, changed: true });
    expect(session.textToColumns.getDialogReadModel({
      destination: { anchor: "B3", sheetId },
    }).errorCode).toBe("mergedCells");
  });

  it("anchors a parse failure range to the requested destination sheet", () => {
    const { engine, session, sheetId } = setup();
    const destinationSheetId = engine.addSheet();
    engine.renameSheet(destinationSheetId, "Output");
    engine.setCellInput(sheetId, 0, 0, '"a,b');
    session.selection.setActiveCell({ row: 0, col: 0 });

    expect(session.textToColumns.getDialogReadModel({
      destination: { anchor: "B3", sheetId: destinationSheetId },
    })).toMatchObject({
      canApply: false,
      destinationRange: {
        start: { row: 2, col: 1 },
        end: { row: 2, col: 1 },
      },
      destinationRangeLabel: "Output!B3",
      errorCode: "unterminatedQuote",
      errorRowLabel: "A1",
    });
  });

  it("routes blank writes through PivotTable protection instead of treating them as no-ops", () => {
    const { engine, session, sheetId } = setup();
    const sourceRows = [
      ["Region", "Units", "Sales"],
      ["East", "2", "20"],
      ["West", "3", "30"],
    ];
    sourceRows.forEach((row, rowIndex) => {
      row.forEach((input, colIndex) => {
        engine.setCellInput(sheetId, rowIndex, colIndex, input);
      });
    });
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
    const created = session.pivotTables.dispatchCreateCommand({
      kind: "createPivotTableFromSelection",
      destination: { kind: "newSheet" },
      initialFieldPlacement: "automatic",
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    engine.setCellInput(sheetId, 4, 0, ",");
    session.sheets.setActiveSheet(sheetId);
    session.selection.setActiveCell({ row: 4, col: 0 });
    const model = session.textToColumns.getDialogReadModel({
      allowOverwrite: true,
      destination: { anchor: "A1", sheetId: created.pivotTable.sheetId },
    });
    expect(model).toMatchObject({
      canApply: true,
      overwriteCount: 2,
      preview: { rows: [["", ""]] },
    });

    expect(session.textToColumns.execute(model.command!)).toMatchObject({
      changedCellCount: 0,
      code: "writeRejected",
      ok: false,
      writeResult: { ok: false, error: { code: "protectedPivotTableRegion" } },
    });
  });

  it("rejects a blank output targeting a spill child without mutating the spill", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, ",");
    engine.setCellInput(sheetId, 0, 2, "=SEQUENCE(1,2,10,5)");
    expect(engine.getCellData(sheetId, 0, 3)).toMatchObject({
      input: "",
      spill: { kind: "child", anchor: { row: 0, col: 2 } },
    });
    session.selection.setActiveCell({ row: 0, col: 0 });
    const model = session.textToColumns.getDialogReadModel({
      allowOverwrite: true,
      destination: { anchor: "D1", sheetId },
    });
    expect(model).toMatchObject({
      canApply: false,
      errorCode: "spillChildDestination",
      overwriteCount: 1,
    });

    expect(session.textToColumns.execute(model.command!)).toMatchObject({
      changedCellCount: 0,
      code: "spillChildDestination",
      ok: false,
      overwriteCount: 1,
    });
    expect(engine.getCellData(sheetId, 0, 2)).toMatchObject({
      input: "=SEQUENCE(1,2,10,5)",
      spill: { kind: "anchor", width: 2, height: 1 },
    });
    expect(engine.getCellData(sheetId, 0, 3)).toMatchObject({
      input: "",
      spill: { kind: "child", anchor: { row: 0, col: 2 } },
    });
    expect(value(engine, sheetId, 0, 3)).toBe(15);
    expect(session.getState().undoStack).toHaveLength(0);
  });

  it("keeps the destination atomic when data validation rejects a split field", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "Tea,Maybe");
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 2, col: 3 }, end: { row: 2, col: 3 } }],
      values: ["Yes", "No"],
      errorMessage: { message: "Choose Yes or No." },
    });
    session.selection.setActiveCell({ row: 0, col: 0 });
    const model = session.textToColumns.getDialogReadModel({
      destination: { anchor: "C3", sheetId },
    });

    expect(session.textToColumns.execute(model.command!)).toMatchObject({
      changedCellCount: 0,
      code: "writeRejected",
      ok: false,
      writeResult: { ok: false, error: { code: "dataValidation" } },
    });
    expect(engine.getCellData(sheetId, 2, 2)).toBeUndefined();
    expect(engine.getCellData(sheetId, 2, 3)).toBeUndefined();
    expect(session.getState().undoStack).toHaveLength(0);
  });

  it("bounds source rows and output cells before commit", () => {
    const largeSource = setup(10_001, 2);
    largeSource.engine.setCellInput(largeSource.sheetId, 0, 0, "a,b");
    largeSource.session.selection.setRange(
      { row: 0, col: 0 },
      { row: 10_000, col: 0 },
    );
    expect(largeSource.session.textToColumns.getReadModel().enabled).toBe(false);
    expect(largeSource.session.textToColumns.getDialogReadModel().errorCode)
      .toBe("sourceTooLarge");

    const wideOutput = setup(20, 2);
    wideOutput.engine.setCellInput(
      wideOutput.sheetId,
      0,
      0,
      Array.from({ length: 10_001 }, () => "x").join(","),
    );
    wideOutput.session.selection.setRange({ row: 0, col: 0 }, { row: 9, col: 0 });
    expect(wideOutput.session.textToColumns.getDialogReadModel()).toMatchObject({
      canApply: false,
      errorCode: "destinationTooLarge",
    });
    expect(wideOutput.session.getState().undoStack).toHaveLength(0);
  });

  it("does not create history for a no-op conversion", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "Tea");
    const model = session.textToColumns.getDialogReadModel();
    expect(session.textToColumns.execute(model.command!)).toMatchObject({
      changedCellCount: 0,
      ok: true,
    });
    expect(session.getState().undoStack).toHaveLength(0);
  });
});
