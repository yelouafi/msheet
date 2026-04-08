import { beforeEach, describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "../SpreadsheetEngine";
import { SpreadsheetSession } from "../SpreadsheetSession";

function createHarness() {
  const engine = new SpreadsheetEngine({ persistence: null, rows: 20, cols: 10 });
  const session = new SpreadsheetSession(engine);
  return { engine, session };
}

function cellValue(engine: SpreadsheetEngine, row: number, col: number) {
  const s = engine.getState();
  return engine.getCellData(s.activeSheetId, row, col)?.value ?? null;
}

describe("SpreadsheetSession editing lifecycle", () => {
  let engine: SpreadsheetEngine;
  let session: SpreadsheetSession;

  beforeEach(() => {
    ({ engine, session } = createHarness());
  });

  it("starts editing when text is inserted into the active cell", () => {
    session.insertText("5");
    session.insertText("0");

    expect(engine.getState().editingCell).toEqual({ row: 0, col: 0 });
    expect(engine.getState().editValue).toBe("50");
    expect(session.getState()).toMatchObject({
      editorSelectionStart: 2,
      editorSelectionEnd: 2,
    });

    session.commitEdit();
    expect(cellValue(engine, 0, 0)).toBe(50);
  });

  it("replaces the selected editor range when inserting text", () => {
    session.startEditing("=SUM()");
    session.setEditorSelection(5, 5);
    session.insertText("A1");

    expect(engine.getState().editValue).toBe("=SUM(A1)");
    expect(session.getState()).toMatchObject({
      editorSelectionStart: 7,
      editorSelectionEnd: 7,
    });
  });

  it("finishes active formula ref insertion before accepting more typed text", () => {
    session.startEditing("=");
    session.insertFormulaRef({ row: 0, col: 0 });
    expect(engine.getState().formulaRefAnchor).toEqual({ row: 0, col: 0 });

    session.insertText("+");
    expect(engine.getState().formulaRefAnchor).toBeNull();
    expect(engine.getState().editValue).toBe("=A1+");
    expect(session.getState()).toMatchObject({
      editorSelectionStart: 4,
      editorSelectionEnd: 4,
    });
  });

  it("resets logical editor selection when editing is cancelled", () => {
    session.startEditing("hello");
    session.setEditorSelection(1, 4);

    session.cancelEdit();

    expect(engine.getState().editingCell).toBeNull();
    expect(session.getState()).toMatchObject({
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
    });
  });
});

describe("SpreadsheetSession navigation and semantic commands", () => {
  let engine: SpreadsheetEngine;
  let session: SpreadsheetSession;

  beforeEach(() => {
    ({ engine, session } = createHarness());
  });

  it("navigates the active cell without entering edit mode", () => {
    session.navigate("right");
    session.navigate("down");

    expect(engine.getState().selection.activeCell).toEqual({ row: 1, col: 1 });
    expect(engine.getState().editingCell).toBeNull();
  });

  it("extends the selection with shift navigation", () => {
    session.navigate("right", true);
    session.navigate("down", true);

    const s = engine.getState();
    expect(s.selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(s.selection.ranges[0].start).toEqual({ row: 0, col: 0 });
    expect(s.selection.ranges[0].end).toEqual({ row: 1, col: 1 });
  });

  it("tabs between cells when not editing", () => {
    session.tab();
    expect(engine.getState().selection.activeCell).toEqual({ row: 0, col: 1 });

    session.tab(true);
    expect(engine.getState().selection.activeCell).toEqual({ row: 0, col: 0 });
  });

  it("starts editing from the grid on enter and commits with movement", () => {
    session.enterFromGrid();
    expect(engine.getState().editingCell).toEqual({ row: 0, col: 0 });

    session.setEditValue("42");
    session.commitEditAndMove(1, 0);

    expect(cellValue(engine, 0, 0)).toBe(42);
    expect(engine.getState().selection.activeCell).toEqual({ row: 1, col: 0 });
  });

  it("clears the selected range through the semantic session API", () => {
    engine.setCellInput(0, 0, "10");
    engine.setCellInput(0, 1, "20");
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });

    session.clearSelection();

    expect(cellValue(engine, 0, 0)).toBeNull();
    expect(cellValue(engine, 0, 1)).toBeNull();
  });

  it("double-click editing targets the clicked cell", () => {
    engine.setCellInput(1, 1, "hello");

    session.doubleClickCell({ row: 1, col: 1 });

    expect(engine.getState().selection.activeCell).toEqual({ row: 1, col: 1 });
    expect(engine.getState().editingCell).toEqual({ row: 1, col: 1 });
    expect(engine.getState().editValue).toBe("hello");
  });

  it("toggles formatting through semantic commands", () => {
    engine.setCellInput(0, 0, "text");
    session.setActiveCell({ row: 0, col: 0 });

    session.toggleFormat("bold");
    session.toggleFormat("italic");

    let cell = engine.getCellData(engine.getState().activeSheetId, 0, 0);
    expect(cell?.format).toMatchObject({ bold: true, italic: true });

    session.toggleFormat("bold");
    cell = engine.getCellData(engine.getState().activeSheetId, 0, 0);
    expect(cell?.format?.bold).toBe(false);
  });

  it("proxies history operations through the semantic session API", () => {
    session.startEditing("hello");
    session.commitEdit();
    expect(cellValue(engine, 0, 0)).toBe("hello");

    session.undo();
    expect(cellValue(engine, 0, 0)).toBeNull();

    session.redo();
    expect(cellValue(engine, 0, 0)).toBe("hello");
  });
});

describe("SpreadsheetSession formula semantics", () => {
  let engine: SpreadsheetEngine;
  let session: SpreadsheetSession;

  beforeEach(() => {
    ({ engine, session } = createHarness());
    engine.setCellInput(0, 0, "5");
    engine.setCellInput(1, 0, "10");
    engine.setCellInput(2, 0, "15");
    engine.setCellInput(1, 1, "42");
  });

  it("builds a formula from direct session ref commands", () => {
    session.startEditing("+");
    session.insertFormulaRef({ row: 1, col: 1 });
    session.finishFormulaRef();
    session.commitEdit();

    const s = engine.getState();
    expect(engine.getCellData(s.activeSheetId, 0, 0)?.input).toBe("=B2");
    expect(cellValue(engine, 0, 0)).toBe(42);
  });

  it("uses arrow navigation to insert and extend refs in formula mode", () => {
    session.setActiveCell({ row: 3, col: 0 });
    session.startEditing("=SUM(");

    session.navigate("up");
    expect(engine.getState().editValue).toBe("=SUM(A3");

    session.navigate("up", true);
    expect(engine.getState().editValue).toBe("=SUM(A3:A2");

    session.finishFormulaRef();
    session.setEditValue("=SUM(A3:A2)");
    session.commitEdit();
    expect(cellValue(engine, 3, 0)).toBe(25);
  });
});
