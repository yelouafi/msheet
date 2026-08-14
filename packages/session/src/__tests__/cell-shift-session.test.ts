import { describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";
import { unwrapCellValue } from "./helpers/cell-values";

function setup() {
  const engine = new SpreadsheetEngine({ persistence: null, rows: 30, cols: 12 });
  const session = new SpreadsheetSession(engine);
  return { engine, session, sheetId: session.getState().activeSheetId };
}

describe("SpreadsheetSession cell shifts", () => {
  it("owns availability and insert/delete dialog read models", () => {
    const { session } = setup();
    session.selection.setRange({ row: 1, col: 0 }, { row: 1, col: 2 });

    expect(session.structural.getCellShiftReadModel()).toEqual({
      deleteEnabled: true,
      deleteOptions: [
        expect.objectContaining({ shift: "up", enabled: true }),
        expect.objectContaining({ shift: "left", enabled: true }),
      ],
      insertEnabled: true,
      insertOptions: [
        expect.objectContaining({ shift: "down", enabled: true }),
        expect.objectContaining({ shift: "right", enabled: true }),
      ],
    });
    expect(session.structural.getInsertCellsDialogReadModel()).toMatchObject({
      defaultShift: "down",
      enabled: true,
      mode: "insert",
      rangeLabel: "A2:C2",
    });
    expect(session.structural.getDeleteCellsDialogReadModel()).toMatchObject({
      defaultShift: "up",
      enabled: true,
      mode: "delete",
      rangeLabel: "A2:C2",
    });
  });

  it("records each cell shift as one semantic undo/redo operation", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 1, 0, "20");
    engine.setCellInput(sheetId, 0, 2, "=A1");
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.copy();

    expect(session.structural.execute({ kind: "insertCells", shift: "down" })).toBe(true);
    expect(session.getState().undoStack).toHaveLength(1);
    expect(session.getState().clipboardOverlayVisible).toBe(false);
    expect(unwrapCellValue(engine.getCellData(sheetId, 1, 0)?.value ?? null)).toBe(10);
    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("=A2");

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(unwrapCellValue(engine.getCellData(sheetId, 0, 0)?.value ?? null)).toBe(10);
    expect(unwrapCellValue(engine.getCellData(sheetId, 1, 0)?.value ?? null)).toBe(20);
    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("=A1");

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
    expect(unwrapCellValue(engine.getCellData(sheetId, 1, 0)?.value ?? null)).toBe(10);
  });

  it("preserves the selection and blocks commands while editing", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "A");
    engine.setCellInput(sheetId, 0, 1, "B");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    const selection = session.getState().selection;

    session.editor.startEditing("draft");
    expect(session.structural.getCellShiftReadModel().insertEnabled).toBe(false);
    expect(session.structural.insertCells("down")).toBe(false);
    session.editor.cancelEdit();

    expect(session.structural.deleteCells("left")).toBe(true);
    expect(session.getState().selection).toEqual(selection);
    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
  });

  it("disables shifts that would split a table", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "Name");
    engine.setCellInput(sheetId, 0, 1, "Value");
    expect(engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 1 },
    })).not.toBeNull();
    session.selection.setActiveCell({ row: 0, col: 0 });

    const readModel = session.structural.getCellShiftReadModel();
    expect(readModel.insertEnabled).toBe(false);
    expect(readModel.deleteEnabled).toBe(false);
    expect(session.structural.dispatch({ kind: "insertCells", shift: "down" })).toBe(false);
  });
});
