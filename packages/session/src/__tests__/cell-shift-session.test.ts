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
      defaultOptionId: "down",
      enabled: true,
      mode: "insert",
      options: [
        { command: { kind: "insertCells", shift: "right" }, enabled: true, id: "right" },
        { command: { kind: "insertCells", shift: "down" }, enabled: true, id: "down" },
        { command: { kind: "insertRowsAbove" }, enabled: true, id: "entireRow" },
        { command: { kind: "insertColumnsLeft" }, enabled: true, id: "entireColumn" },
      ],
      rangeLabel: "A2:C2",
    });
    expect(session.structural.getDeleteCellsDialogReadModel()).toMatchObject({
      defaultOptionId: "up",
      enabled: true,
      mode: "delete",
      options: [
        { command: { kind: "deleteCells", shift: "left" }, enabled: true, id: "left" },
        { command: { kind: "deleteCells", shift: "up" }, enabled: true, id: "up" },
        { command: { kind: "deleteRows" }, enabled: true, id: "entireRow" },
        { command: { kind: "deleteColumns" }, enabled: true, id: "entireColumn" },
      ],
      rangeLabel: "A2:C2",
    });
  });

  it("uses the selected height or width for entire-row and entire-column insertion", () => {
    {
      const { engine, session, sheetId } = setup();
      engine.setCellInput(sheetId, 1, 0, "first row");
      engine.setCellInput(sheetId, 2, 0, "second row");
      session.selection.setRange({ row: 1, col: 2 }, { row: 2, col: 4 });
      const selection = session.getState().selection;
      const option = session.structural.getInsertCellsDialogReadModel().options
        .find((candidate) => candidate.id === "entireRow")!;

      expect(session.structural.dispatch(option.command)).toBe(true);
      expect(session.getState().selection).toEqual(selection);
      expect(engine.getCellData(sheetId, 1, 0)).toBeUndefined();
      expect(engine.getCellData(sheetId, 2, 0)).toBeUndefined();
      expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("first row");
      expect(engine.getCellData(sheetId, 4, 0)?.input).toBe("second row");
      expect(session.getState().undoStack).toHaveLength(1);
      session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
      expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("first row");
    }

    {
      const { engine, session, sheetId } = setup();
      engine.setCellInput(sheetId, 0, 1, "first column");
      engine.setCellInput(sheetId, 0, 2, "second column");
      session.selection.setRange({ row: 3, col: 1 }, { row: 5, col: 2 });
      const selection = session.getState().selection;
      const option = session.structural.getInsertCellsDialogReadModel().options
        .find((candidate) => candidate.id === "entireColumn")!;

      expect(session.structural.dispatch(option.command)).toBe(true);
      expect(session.getState().selection).toEqual(selection);
      expect(engine.getCellData(sheetId, 0, 1)).toBeUndefined();
      expect(engine.getCellData(sheetId, 0, 2)).toBeUndefined();
      expect(engine.getCellData(sheetId, 0, 3)?.input).toBe("first column");
      expect(engine.getCellData(sheetId, 0, 4)?.input).toBe("second column");
      expect(session.getState().undoStack).toHaveLength(1);
    }
  });

  it("uses the selected height or width for entire-row and entire-column deletion", () => {
    {
      const { engine, session, sheetId } = setup();
      engine.setCellInput(sheetId, 3, 0, "after rows");
      session.selection.setRange({ row: 1, col: 2 }, { row: 2, col: 4 });
      const selection = session.getState().selection;
      const option = session.structural.getDeleteCellsDialogReadModel().options
        .find((candidate) => candidate.id === "entireRow")!;

      expect(session.structural.dispatch(option.command)).toBe(true);
      expect(session.getState().selection).toEqual(selection);
      expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("after rows");
      expect(session.getState().undoStack).toHaveLength(1);
      session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
      expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("after rows");
    }

    {
      const { engine, session, sheetId } = setup();
      engine.setCellInput(sheetId, 0, 3, "after columns");
      session.selection.setRange({ row: 3, col: 1 }, { row: 5, col: 2 });
      const selection = session.getState().selection;
      const option = session.structural.getDeleteCellsDialogReadModel().options
        .find((candidate) => candidate.id === "entireColumn")!;

      expect(session.structural.dispatch(option.command)).toBe(true);
      expect(session.getState().selection).toEqual(selection);
      expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("after columns");
      expect(session.getState().undoStack).toHaveLength(1);
    }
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
    expect(session.structural.getInsertCellsDialogReadModel()).toMatchObject({
      defaultOptionId: "entireRow",
      enabled: true,
    });
    expect(session.structural.dispatch({ kind: "insertCells", shift: "down" })).toBe(false);
  });

  it("disables every dialog option inside a generated PivotTable region", () => {
    const { engine, session, sheetId } = setup();
    [
      ["Region", "Units", "Sales"],
      ["East", "2", "20"],
      ["West", "3", "30"],
    ].forEach((inputs, row) => {
      inputs.forEach((input, col) => engine.setCellInput(sheetId, row, col, input));
    });
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
    const created = session.pivotTables.createFromSelection(undefined, {
      initialFieldPlacement: "automatic",
    });
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    session.sheets.setActiveSheet(created.pivotTable.sheetId);
    const region = engine.getPivotTableResultState(created.pivotTable.id)?.region?.range;
    expect(region).toBeDefined();
    session.selection.setActiveCell({
      row: region!.start.row + 1,
      col: region!.start.col + 1,
    });

    const insertDialog = session.structural.getInsertCellsDialogReadModel();
    const deleteDialog = session.structural.getDeleteCellsDialogReadModel();
    expect(insertDialog.enabled).toBe(false);
    expect(deleteDialog.enabled).toBe(false);
    expect(insertDialog.options.every((option) => !option.enabled)).toBe(true);
    expect(deleteDialog.options.every((option) => !option.enabled)).toBe(true);
    for (const option of [...insertDialog.options, ...deleteDialog.options]) {
      expect(session.structural.dispatch(option.command)).toBe(false);
    }
  });
});
