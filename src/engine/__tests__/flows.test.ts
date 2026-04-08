import { beforeEach, describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "../SpreadsheetEngine";
import { SpreadsheetSession } from "../SpreadsheetSession";
import { SpreadsheetInteractionController } from "../InteractionController";

function createHarness() {
  const engine = new SpreadsheetEngine({ persistence: null, rows: 20, cols: 10 });
  const session = new SpreadsheetSession(engine);
  const controller = new SpreadsheetInteractionController(session);
  return { engine, session, controller };
}

function cellValue(engine: SpreadsheetEngine, row: number, col: number) {
  const s = engine.getState();
  return engine.getCellData(s.activeSheetId, row, col)?.value ?? null;
}

describe("headless spreadsheet flows", () => {
  let engine: SpreadsheetEngine;
  let session: SpreadsheetSession;
  let controller: SpreadsheetInteractionController;

  beforeEach(() => {
    ({ engine, session, controller } = createHarness());
  });

  it("builds a formula through typing, ref clicks, and commit", () => {
    engine.setCellInput(0, 0, "10");
    engine.setCellInput(0, 1, "20");
    session.setActiveCell({ row: 0, col: 2 });

    expect(controller.handleGridKey({ key: "=" })).toBe(true);
    controller.pointerDownOnCell({ row: 0, col: 0 });
    controller.pointerUp();

    session.insertText("+");

    controller.pointerDownOnCell({ row: 0, col: 1 });
    controller.pointerUp();

    expect(engine.getState().editValue).toBe("=A1+B1");
    expect(controller.handleEditorKey({ key: "Enter" }, "cell")).toBe(true);
    expect(cellValue(engine, 0, 2)).toBe(30);
    expect(engine.getState().selection.activeCell).toEqual({ row: 1, col: 2 });
  });

  it("builds a range formula through arrow-based ref insertion", () => {
    engine.setCellInput(0, 0, "5");
    engine.setCellInput(1, 0, "10");
    engine.setCellInput(2, 0, "15");
    session.setActiveCell({ row: 3, col: 0 });

    expect(controller.handleGridKey({ key: "=" })).toBe(true);
    session.insertText("SUM(");

    expect(controller.handleEditorKey({ key: "ArrowUp" }, "cell")).toBe(true);
    expect(controller.handleEditorKey({ key: "ArrowUp", shift: true }, "cell")).toBe(true);
    expect(engine.getState().editValue).toBe("=SUM(A3:A2");

    session.insertText(")");

    expect(controller.handleEditorKey({ key: "Enter" }, "cell")).toBe(true);
    expect(cellValue(engine, 3, 0)).toBe(25);
    expect(engine.getState().selection.activeCell).toEqual({ row: 4, col: 0 });
  });

  it("keeps editing on the original sheet while inserting a cross-sheet ref", () => {
    const sheet1Id = engine.getState().activeSheetId;
    engine.setCellInput(0, 0, "50");

    engine.addSheet();
    const sheet2Id = engine.getState().activeSheetId;
    session.setActiveCell({ row: 0, col: 0 });

    expect(controller.handleGridKey({ key: "=" })).toBe(true);

    engine.setActiveSheet(sheet1Id);
    controller.pointerDownOnCell({ row: 0, col: 0 });
    controller.pointerUp();
    expect(engine.getState().editValue).toBe("=Sheet1!A1");

    session.insertText("+1");
    engine.setActiveSheet(sheet2Id);

    expect(controller.handleEditorKey({ key: "Enter" }, "formulaBar")).toBe(true);
    expect(engine.getCellData(sheet2Id, 0, 0)?.input).toBe("=Sheet1!A1+1");
    expect(engine.getCellData(sheet2Id, 0, 0)?.value).toBe(51);
  });

  it("copies, navigates, pastes, then undoes and redoes the flow", () => {
    engine.setCellInput(0, 0, "A");
    engine.setCellInput(0, 1, "B");
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    engine.copy();

    expect(controller.handleGridKey({ key: "ArrowDown" })).toBe(true);
    expect(controller.handleGridKey({ key: "ArrowDown" })).toBe(true);
    expect(controller.handleGridKey({ key: "ArrowRight" })).toBe(true);
    expect(controller.handleGridKey({ key: "ArrowRight" })).toBe(true);

    engine.paste();
    expect(cellValue(engine, 2, 2)).toBe("A");
    expect(cellValue(engine, 2, 3)).toBe("B");

    session.undo();
    expect(cellValue(engine, 2, 2)).toBeNull();
    expect(cellValue(engine, 2, 3)).toBeNull();

    session.redo();
    expect(cellValue(engine, 2, 2)).toBe("A");
    expect(cellValue(engine, 2, 3)).toBe("B");
  });
});
