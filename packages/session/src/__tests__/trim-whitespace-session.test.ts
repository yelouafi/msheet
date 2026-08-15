import { describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";
import type { GridContextMenuCommandItem } from "../grid-context-menu-model";

function setup(rows = 20, cols = 10) {
  const engine = new SpreadsheetEngine({ persistence: null, rows, cols });
  const session = new SpreadsheetSession(engine);
  const sheetId = session.getState().activeSheetId;
  return { engine, session, sheetId };
}

describe("SpreadsheetSession Trim Whitespace", () => {
  it("captures a coalesced multi-range command and records one undoable cleanup", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "  North  ");
    engine.setCellInput(sheetId, 0, 1, " South ");
    engine.setCellInput(sheetId, 1, 0, "  Tea   leaves ");
    engine.setCellInput(sheetId, 1, 1, "clean");
    engine.setCellInput(sheetId, 1, 2, " Mint ");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
    session.selection.addRange({ row: 1, col: 1 }, { row: 1, col: 2 });

    const selectionBefore = structuredClone(session.getState().selection);
    const model = session.trimWhitespace.getReadModel();
    expect(model).toMatchObject({
      enabled: true,
      errorCode: null,
      selectedCellCount: 5,
    });
    expect(model.command).toMatchObject({
      kind: "trimWhitespace",
      sheetId,
    });
    const historyLength = session.getState().undoStack.length;

    expect(session.trimWhitespace.dispatch(model.command)).toMatchObject({
      changedCellCount: 4,
      ok: true,
      scannedCellCount: 5,
    });
    expect(session.getState().undoStack).toHaveLength(historyLength + 1);
    expect(session.getState().selection).toEqual(selectionBefore);
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("North");
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("South");
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Tea leaves");
    expect(engine.getCellData(sheetId, 1, 2)?.input).toBe("Mint");

    session.undo();
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("  North  ");
    expect(engine.getCellData(sheetId, 1, 2)?.input).toBe(" Mint ");
    session.redo();
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("North");
    expect(engine.getCellData(sheetId, 1, 2)?.input).toBe("Mint");

    const noOpHistoryLength = session.getState().undoStack.length;
    expect(session.trimWhitespace.execute(model.command!)).toMatchObject({
      changedCellCount: 0,
      ok: true,
      scannedCellCount: 5,
    });
    expect(session.getState().undoStack).toHaveLength(noOpHistoryLength);
  });

  it("routes the captured descriptor through the cell context-menu model", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "  Rabat   Sale  ");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });

    const contextModel = session.gridContextMenu.getModel("cell");
    const cleanupSection = contextModel.sections.find((section) => section.kind === "dataCleanup");
    const item = cleanupSection?.items.find(
      (candidate): candidate is GridContextMenuCommandItem => candidate.kind === "trimWhitespace",
    );
    expect(item).toMatchObject({ enabled: true, kind: "trimWhitespace" });
    expect(item?.command).toEqual(session.trimWhitespace.getReadModel().command);
    expect(contextModel.dispatchCommand(item!.command)).toBe(true);
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("Rabat Sale");
    expect(session.gridContextMenu.dispatch({ kind: "trimWhitespace" })).toBe(false);
  });

  it("disables cleanup while editing and rejects over-limit selections", () => {
    const editing = setup();
    editing.engine.setCellInput(editing.sheetId, 0, 0, " value ");
    editing.session.editor.startEditing("draft");
    expect(editing.session.trimWhitespace.getReadModel()).toMatchObject({
      command: null,
      enabled: false,
      errorCode: "editing",
      selectedCellCount: 1,
    });

    const large = setup(1_001, 101);
    large.session.selection.setRange({ row: 0, col: 0 }, { row: 1_000, col: 100 });
    expect(large.session.trimWhitespace.getReadModel()).toMatchObject({
      command: null,
      enabled: false,
      errorCode: "sourceTooLarge",
    });
  });

  it("returns a write rejection without adding history or partially changing cells", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, " x ");
    engine.setCellInput(sheetId, 0, 1, " y ");
    engine.addNumericDataValidationRule(sheetId, {
      allowBlank: false,
      invalidBehavior: "reject",
      mode: "textLength",
      operand: 3,
      operator: "equal",
      ranges: [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
    });
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    const historyLength = session.getState().undoStack.length;

    expect(session.trimWhitespace.execute(
      session.trimWhitespace.getReadModel().command!,
    )).toMatchObject({
      changedCellCount: 0,
      code: "writeRejected",
      ok: false,
      scannedCellCount: 2,
    });
    expect(session.getState().undoStack).toHaveLength(historyLength);
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe(" x ");
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe(" y ");
  });
});
