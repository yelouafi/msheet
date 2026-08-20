import { beforeEach, describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "@msheet/session";
import { SpreadsheetInteractionController } from "../InteractionController";

function createHarness() {
  const engine = new SpreadsheetEngine({ persistence: null, rows: 20, cols: 10 });
  const session = new SpreadsheetSession(engine);
  const controller = new SpreadsheetInteractionController(session);
  return { engine, session, controller };
}

function createPivotFilterTarget(
  engine: SpreadsheetEngine,
  session: SpreadsheetSession,
) {
  const sheetId = session.getState().activeSheetId;
  [
    ["Region", "Sales"],
    ["East", "20"],
    ["West", "30"],
  ].forEach((row, rowIndex) => {
    row.forEach((value, colIndex) => {
      engine.setCellInput(sheetId, rowIndex, colIndex, value);
    });
  });
  session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 1 });
  const created = session.pivotTables.createFromSelection();
  if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

  let model = session.pivotTables.getFieldListReadModel();
  const region = model?.fields.find((field) => field.name === "Region");
  const addFilter = region?.addCommands.find(
    (option) => option.area === "filters",
  );
  if (!region || !addFilter) throw new Error("Expected Region filter command");
  const added = session.pivotTables.dispatchFieldCommand(addFilter.command);
  if (!added.ok) throw new Error("Expected Region filter to be added");

  model = session.pivotTables.getFieldListReadModel();
  const filter = model?.areas.filters[0];
  if (!filter) throw new Error("Expected Region filter read model");
  return {
    fieldId: region.id,
    filterId: filter.id,
    pivotTableId: created.pivotTable.id,
  };
}

describe("SpreadsheetInteractionController keyboard routing", () => {
  let engine: SpreadsheetEngine;
  let session: SpreadsheetSession;
  let controller: SpreadsheetInteractionController;

  beforeEach(() => {
    ({ engine, session, controller } = createHarness());
  });

  it("routes grid arrows as navigation while staying in grid mode", () => {
    expect(controller.handleGridKey({ key: "ArrowRight" })).toBe(true);

    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 1 });
    expect(controller.getState()).toMatchObject({
      keyboardTarget: "grid",
      pointerMode: "idle",
    });
  });

  it("starts editing from grid text entry and switches routing to the editor", () => {
    expect(controller.handleGridKey({ key: "x" })).toBe(true);

    expect(session.getState()).toMatchObject({
      editingCell: { row: 0, col: 0 },
      editValue: "x",
    });
    expect(controller.getState()).toMatchObject({
      keyboardTarget: "editor",
      pointerMode: "idle",
    });
  });

  it("starts an editable AutoSum preview from Alt+= and keeps it out of the workbook until commit", () => {
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 1, 0, "20");
    session.selection.setActiveCell({ row: 2, col: 0 });
    const selection = session.getState().selection;

    expect(controller.handleGridKey({ key: "≠", code: "Equal", alt: true })).toBe(true);
    expect(session.getState()).toMatchObject({
      editingCell: { row: 2, col: 0 },
      editValue: "=SUM(A1:A2)",
      selection,
    });
    expect(engine.getCellData(sheetId, 2, 0)).toBeUndefined();
    expect(controller.getState()).toEqual({
      keyboardTarget: "editor",
      pointerMode: "idle",
    });

    session.editor.setEditValue("=COUNT(A1:A2)");
    expect(controller.handleEditorKey({ key: "Enter" }, "formulaBar")).toBe(true);
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("=COUNT(A1:A2)");
    expect(controller.getState().keyboardTarget).toBe("grid");
  });

  it("routes formatting shortcuts through the session while in grid mode", () => {
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 0, 0, "text");

    expect(controller.handleGridKey({ key: "u", ctrl: true })).toBe(true);

    expect(engine.getCellData(sheetId, 0, 0)?.format?.underline).toBe(true);
    expect(controller.getState().keyboardTarget).toBe("grid");
  });

  it("routes Ctrl+D and Ctrl+R to source-edge fill commands", () => {
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 0, 0, "Down");
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 0 });
    expect(controller.handleGridKey({ key: "d", ctrl: true })).toBe(true);
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Down");

    engine.setCellInput(sheetId, 4, 0, "Right");
    session.selection.setRange({ row: 4, col: 0 }, { row: 4, col: 2 });
    expect(controller.handleGridKey({ key: "r", ctrl: true })).toBe(true);
    expect(engine.getCellData(sheetId, 4, 2)?.input).toBe("Right");
    expect(session.getState().undoStack).toHaveLength(2);

    session.selection.setActiveCell({ row: 8, col: 0 });
    expect(controller.handleGridKey({ key: "d", ctrl: true })).toBe(true);
    expect(controller.handleGridKey({ key: "r", ctrl: true })).toBe(true);
    expect(session.getState().undoStack).toHaveLength(2);
  });

  it("preserves clipboard overlays for navigation keys and dismisses them for edits", () => {
    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(controller.handleGridKey({ key: "ArrowRight" })).toBe(true);
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(controller.handleGridKey({ key: "x" })).toBe(true);
    expect(session.getState().clipboardOverlayVisible).toBe(false);
  });

  it("consumes Delete when validation rejects clearing the selection", () => {
    const sheetId = session.getState().activeSheetId;
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      values: ["North"],
      allowBlank: false,
    });
    engine.setCellInput(sheetId, 0, 0, "North");
    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(controller.handleGridKey({ key: "Delete" })).toBe(true);
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("North");
    expect(session.getState().clipboardOverlayVisible).toBe(false);
    expect(session.getState().dataValidationFeedback).toMatchObject({
      kind: "error",
      coord: { row: 0, col: 0 },
    });
  });

  it("toggles checkbox values with Space and pointer intents as separate history entries", () => {
    const sheetId = session.getState().activeSheetId;
    session.dataValidation.applyCheckboxRule({
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      allowBlank: true,
    });

    expect(controller.handleGridKey({ key: " " })).toBe(true);
    expect(engine.getCellData(sheetId, 0, 0)?.value).toBe(true);
    expect(controller.pointerDownOnCell({ row: 0, col: 0 })).toBe(true);
    expect(engine.getCellData(sheetId, 0, 0)?.value).toBe(false);
    expect(controller.getState().pointerMode).toBe("idle");

    session.undo();
    expect(engine.getCellData(sheetId, 0, 0)?.value).toBe(true);
    session.undo();
    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
  });

  it("selects an inactive checkbox cell before toggling it", () => {
    const sheetId = session.getState().activeSheetId;
    session.dataValidation.applyCheckboxRule({
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
      allowBlank: true,
    });
    session.selection.setActiveCell({ row: 0, col: 0 });

    expect(controller.pointerDownOnCell({ row: 1, col: 0 })).toBe(true);
    expect(session.getState().selection.activeCell).toEqual({ row: 1, col: 0 });
    expect(engine.getCellData(sheetId, 1, 0)?.value).toBe(true);
  });

  it("commits from the cell editor and moves selection", () => {
    session.editor.startEditing("42");

    expect(controller.handleEditorKey({ key: "Enter" }, "cell")).toBe(true);

    expect(session.getState().editingCell).toBeNull();
    expect(session.getState().selection.activeCell).toEqual({ row: 1, col: 0 });
    expect(controller.getState()).toEqual({
      keyboardTarget: "grid",
      pointerMode: "idle",
    });
  });

  it("commits from the formula bar without moving selection", () => {
    session.editor.startEditing("42");

    expect(controller.handleEditorKey({ key: "Enter" }, "formulaBar")).toBe(true);

    expect(session.getState().editingCell).toBeNull();
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(controller.getState().keyboardTarget).toBe("grid");
  });

  it("keeps rejected edits active across Enter, Tab, and pointer navigation", () => {
    const sheetId = session.getState().activeSheetId;
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      values: ["Yes"],
      errorMessage: { message: "Choose Yes." },
    });
    session.editor.startEditing("Maybe");

    expect(controller.handleEditorKey({ key: "Enter" }, "cell")).toBe(true);
    expect(session.getState()).toMatchObject({
      editingCell: { row: 0, col: 0 },
      selection: { activeCell: { row: 0, col: 0 } },
      editValidationError: "Choose Yes.",
    });
    expect(controller.getState().keyboardTarget).toBe("editor");

    session.editor.setEditValue("Maybe");
    expect(controller.handleEditorKey({ key: "Tab" }, "cell")).toBe(true);
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(controller.getState().keyboardTarget).toBe("editor");

    controller.pointerDownOnCell({ row: 1, col: 1 });
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(session.getState().editingCell).toEqual({ row: 0, col: 0 });
    expect(controller.getState()).toEqual({
      keyboardTarget: "editor",
      pointerMode: "idle",
    });
  });

  it("inserts soft line breaks from editor surfaces without committing", () => {
    session.editor.startEditing("42");

    expect(controller.handleEditorKey({ key: "Enter", alt: true }, "cell")).toBe(true);

    expect(session.getState()).toMatchObject({
      editingCell: { row: 0, col: 0 },
      editValue: "42\n",
      editorSelectionStart: 3,
      editorSelectionEnd: 3,
    });
    expect(controller.getState()).toEqual({
      keyboardTarget: "editor",
      pointerMode: "idle",
    });
  });

  it("inserts soft line breaks from the formula bar without moving selection", () => {
    session.editor.startEditing("42");

    expect(controller.handleEditorKey({ key: "Enter", ctrl: true }, "formulaBar")).toBe(true);

    expect(session.getState()).toMatchObject({
      editingCell: { row: 0, col: 0 },
      editValue: "42\n",
      editorSelectionStart: 3,
      editorSelectionEnd: 3,
      selection: {
        activeCell: { row: 0, col: 0 },
      },
    });
    expect(controller.getState()).toEqual({
      keyboardTarget: "editor",
      pointerMode: "idle",
    });
  });

  it("cancels editing from the editor surface and restores grid routing", () => {
    session.editor.startEditing("42");

    expect(controller.handleEditorKey({ key: "Escape" }, "cell")).toBe(true);

    expect(session.getState().editingCell).toBeNull();
    expect(controller.getState()).toEqual({
      keyboardTarget: "grid",
      pointerMode: "idle",
    });
  });
});

describe("SpreadsheetInteractionController pointer policy", () => {
  let engine: SpreadsheetEngine;
  let session: SpreadsheetSession;
  let controller: SpreadsheetInteractionController;

  beforeEach(() => {
    ({ engine, session, controller } = createHarness());
  });

  it("routes PivotTable grid filter-menu intents through session targets", () => {
    const target = createPivotFilterTarget(engine, session);

    expect(controller.handlePivotTableFilterMenuIntent({
      kind: "openPivotTableFilterMenu",
      target,
    })).toBe(true);
    expect(session.pivotTables.getActiveGridFilterMenuTarget()).toEqual(target);
    expect(session.pivotTables.getActiveGridFilterMenuReadModel())
      .toMatchObject({
        fieldLabel: "Region",
        target,
      });

    expect(controller.handlePivotTableFilterMenuIntent({
      kind: "closePivotTableFilterMenu",
    })).toBe(true);
    expect(session.pivotTables.getActiveGridFilterMenuTarget()).toBeNull();

    expect(controller.handlePivotTableFilterMenuIntent({
      kind: "openPivotTableFilterMenu",
      target: { ...target, filterId: "missing-filter" },
    })).toBe(false);
    expect(session.pivotTables.getActiveGridFilterMenuTarget()).toBeNull();
  });

  it("clears a PivotTable grid filter target when grid context leaves the report", () => {
    const target = createPivotFilterTarget(engine, session);
    expect(controller.handlePivotTableFilterMenuIntent({
      kind: "openPivotTableFilterMenu",
      target,
    })).toBe(true);

    session.selection.setActiveCell({ row: 10, col: 9 });

    expect(session.pivotTables.getActiveGridFilterMenuTarget()).toBeNull();
  });

  it("selects a cell on pointer down and extends the selection while dragging", () => {
    controller.pointerDownOnCell({ row: 1, col: 1 });

    expect(session.getState().selection.activeCell).toEqual({ row: 1, col: 1 });
    expect(controller.getState().pointerMode).toBe("selecting");

    controller.pointerMoveToCell({ row: 3, col: 3 });
    expect(session.getState().selection.ranges[0].end).toEqual({ row: 3, col: 3 });

    controller.pointerUp();
    expect(controller.getState()).toEqual({
      keyboardTarget: "grid",
      pointerMode: "idle",
    });
  });

  it("keeps selection drag mode active across intermediate pointer moves", () => {
    controller.pointerDownOnCell({ row: 0, col: 0 });

    controller.pointerMoveToCell({ row: 0, col: 0 });
    expect(controller.getState().pointerMode).toBe("selecting");

    controller.pointerMoveToCell({ row: 0, col: 1 });
    controller.pointerMoveToCell({ row: 1, col: 1 });

    expect(session.getState().selection.ranges[0].end).toEqual({ row: 1, col: 1 });

    controller.pointerUp();
    expect(controller.getState().pointerMode).toBe("idle");
  });

  it("paints a dragged destination once and cancels an armed painter with Escape", () => {
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 0, 0, "Source A");
    engine.setCellInput(sheetId, 0, 1, "Source B");
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.toolbar.formatSelectedCells({ bold: true });
    session.selection.setActiveCell({ row: 0, col: 1 });
    session.toolbar.formatSelectedCells({ bgColor: "#ffee88" });
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });

    expect(controller.startFormatPainting()).toBe(true);
    expect(controller.getState()).toEqual({
      keyboardTarget: "grid",
      pointerMode: "formatPainter",
    });
    expect(session.formatPainter.getReadModel().active).toBe(true);

    engine.setCellInput(sheetId, 3, 3, "Keep A");
    engine.setCellInput(sheetId, 3, 4, "Keep B");
    controller.pointerDownOnCell({ row: 3, col: 3 });
    controller.pointerMoveToCell({ row: 4, col: 6 });
    controller.pointerUp();

    expect(controller.getState().pointerMode).toBe("idle");
    expect(session.formatPainter.getReadModel().active).toBe(false);
    expect(engine.getCellData(sheetId, 3, 3)).toMatchObject({
      input: "Keep A",
      format: { bold: true },
    });
    expect(engine.getCellData(sheetId, 3, 4)).toMatchObject({
      input: "Keep B",
      format: { bgColor: "#ffee88" },
    });
    expect(engine.getCellData(sheetId, 4, 5)?.format?.bold).toBe(true);
    expect(engine.getCellData(sheetId, 4, 6)?.format?.bgColor).toBe("#ffee88");

    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    expect(controller.startFormatPainting()).toBe(true);
    expect(controller.handleGridKey({ key: "Escape" })).toBe(true);
    expect(controller.getState().pointerMode).toBe("idle");
    expect(session.formatPainter.getReadModel().active).toBe(false);
  });

  it("keeps the painter armed when a destination rejects the write", () => {
    const { pivotTableId } = createPivotFilterTarget(engine, session);
    const pivotTable = engine.getPivotTable(pivotTableId);
    const region = engine.getPivotTableResultState(pivotTableId)?.region?.range;
    if (!pivotTable || !region) throw new Error("Expected a generated PivotTable region");
    expect(session.sheets.setActiveSheet(pivotTable.sheetId)).toBe(true);

    const source = {
      row: region.end.row + 2,
      col: region.end.col + 2,
    };
    engine.setCellInput(pivotTable.sheetId, source.row, source.col, "Source");
    session.selection.setActiveCell(source);
    session.toolbar.formatSelectedCells({ bold: true });
    expect(controller.startFormatPainting()).toBe(true);

    controller.pointerDownOnCell(region.start);
    controller.pointerUp();

    expect(controller.getState().pointerMode).toBe("formatPainter");
    expect(session.formatPainter.getReadModel().active).toBe(true);
    expect(controller.handleGridKey({ key: "Escape" })).toBe(true);
    expect(controller.getState().pointerMode).toBe("idle");
    expect(session.formatPainter.getReadModel().active).toBe(false);
  });

  it("extends an existing selection on shift-click", () => {
    controller.pointerDownOnCell({ row: 1, col: 1 });
    controller.pointerUp();

    controller.pointerDownOnCell({ row: 3, col: 3 }, true);

    expect(session.getState().selection).toEqual({
      activeCell: { row: 1, col: 1 },
      ranges: [
        {
          start: { row: 1, col: 1 },
          end: { row: 3, col: 3 },
        },
      ],
    });
  });

  it("adds a disjoint range on additive-click and drags only that range", () => {
    controller.pointerDownOnCell({ row: 0, col: 0 });
    controller.pointerUp();

    controller.pointerDownOnCell({ row: 2, col: 2 }, false, true);
    controller.pointerMoveToCell({ row: 3, col: 3 });
    controller.pointerUp();

    expect(session.getState().selection).toEqual({
      activeCell: { row: 2, col: 2 },
      ranges: [
        {
          start: { row: 0, col: 0 },
          end: { row: 0, col: 0 },
        },
        {
          start: { row: 2, col: 2 },
          end: { row: 3, col: 3 },
        },
      ],
    });
    expect(controller.getState().pointerMode).toBe("idle");
  });

  it("keeps ordinary hyperlink clicks selectable and activates only on modifier-click", () => {
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 2, 2, "Docs");
    engine.setCellHyperlink(sheetId, 2, 2, {
      kind: "external",
      target: "https://example.com/docs",
    });

    expect(controller.pointerDownOnCell({ row: 2, col: 2 })).toBe(true);
    expect(session.getState().selection.activeCell).toEqual({ row: 2, col: 2 });
    expect(session.hyperlinks.takeHostEvent()).toBeNull();
    controller.pointerUp();

    expect(controller.pointerDownOnCell({ row: 2, col: 2 }, false, true)).toBe(true);
    expect(controller.getState().pointerMode).toBe("idle");
    expect(session.hyperlinks.takeHostEvent()).toMatchObject({
      kind: "external",
      url: "https://example.com/docs",
    });
  });

  it("keeps keyboard input routed to the editor after formula ref clicks", () => {
    session.editor.startEditing("=");

    controller.pointerDownOnCell({ row: 0, col: 0 });

    expect(session.getState().editValue).toBe("=A1");
    expect(controller.getState()).toMatchObject({
      keyboardTarget: "editor",
      pointerMode: "formulaRef",
    });

    controller.pointerUp();
    expect(controller.getState()).toMatchObject({
      keyboardTarget: "editor",
      pointerMode: "idle",
    });

    session.editor.insertText("+");
    expect(session.getState()).toMatchObject({
      editValue: "=A1+",
      editCursorPos: 4,
      editorSelectionStart: 4,
      editorSelectionEnd: 4,
    });
    expect(controller.getState().keyboardTarget).toBe("editor");
  });

  it("builds formula ranges through pointer drag without dropping editor routing", () => {
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 1, 1, "42");
    engine.setCellInput(sheetId, 2, 1, "8");
    session.editor.startEditing("=SUM(");

    controller.pointerDownOnCell({ row: 1, col: 1 });
    controller.pointerMoveToCell({ row: 2, col: 1 });

    expect(session.getState().editValue).toBe("=SUM(B2:B3");
    expect(controller.getState().pointerMode).toBe("formulaRef");

    controller.pointerUp();
    expect(controller.getState()).toEqual({
      keyboardTarget: "editor",
      pointerMode: "idle",
    });
  });

  it("inserts the merge anchor when clicking a merged block during formula editing", () => {
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 0, col: 1 },
    });
    session.selection.setActiveCell({ row: 0, col: 2 });
    session.editor.startEditing("=");

    controller.pointerDownOnCell({ row: 0, col: 1 });
    controller.pointerUp();

    expect(session.getState().editValue).toBe("=A1");
  });
});
