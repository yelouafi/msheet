import { describe, it, expect, beforeEach } from "vitest";
import { SpreadsheetEngine } from "../SpreadsheetEngine";
import { commands } from "../index";
import { ErrorType, SpreadsheetError } from "../core/errors";

// Helper: create a fresh headless engine (no persistence, small grid)
function createEngine() {
  return new SpreadsheetEngine({ persistence: null, rows: 20, cols: 10 });
}

// Helper: get the value of a cell on the active sheet
function cellValue(engine: SpreadsheetEngine, row: number, col: number) {
  const s = engine.getState();
  return engine.getCellData(s.activeSheetId, row, col)?.value ?? null;
}

// =========================================================================
// Basic cell editing
// =========================================================================
describe("basic cell editing", () => {
  let engine: SpreadsheetEngine;

  beforeEach(() => {
    engine = createEngine();
  });

  it("should set a numeric value", () => {
    engine.setCellInput(0, 0, "42");
    expect(cellValue(engine, 0, 0)).toBe(42);
  });

  it("should set a string value", () => {
    engine.setCellInput(0, 0, "hello");
    expect(cellValue(engine, 0, 0)).toBe("hello");
  });

  it("should set a boolean value", () => {
    engine.setCellInput(0, 0, "TRUE");
    expect(cellValue(engine, 0, 0)).toBe(true);
  });

  it("should clear a cell with empty input", () => {
    engine.setCellInput(0, 0, "42");
    engine.setCellInput(0, 0, "");
    const s = engine.getState();
    expect(engine.getCellData(s.activeSheetId, 0, 0)).toBeUndefined();
  });

  it("should evaluate a simple formula", () => {
    engine.setCellInput(0, 0, "10");
    engine.setCellInput(0, 1, "20");
    engine.setCellInput(0, 2, "=A1+B1");
    expect(cellValue(engine, 0, 2)).toBe(30);
  });

  it("should treat a leading plus as formula shorthand and canonicalize storage", () => {
    engine.setCellInput(0, 0, "10");
    engine.setCellInput(0, 1, "20");
    engine.setCellInput(0, 2, "+A1+B1");

    const s = engine.getState();
    expect(engine.getCellData(s.activeSheetId, 0, 2)?.input).toBe("=A1+B1");
    expect(cellValue(engine, 0, 2)).toBe(30);
  });

  it("should recalculate when a dependency changes", () => {
    engine.setCellInput(0, 0, "10");
    engine.setCellInput(0, 1, "=A1*2");
    expect(cellValue(engine, 0, 1)).toBe(20);

    // Change the dependency
    engine.setCellInput(0, 0, "5");
    expect(cellValue(engine, 0, 1)).toBe(10);
  });

  it("should detect circular references", () => {
    engine.setCellInput(0, 0, "=B1");
    engine.setCellInput(0, 1, "=A1");
    const v = cellValue(engine, 0, 0);
    expect(v).toBeInstanceOf(SpreadsheetError);
  });
});

// =========================================================================
// Interactive editing via commands
// =========================================================================
describe("interactive editing via commands", () => {
  let engine: SpreadsheetEngine;

  beforeEach(() => {
    engine = createEngine();
  });

  it("should type a character to start editing, then commit with enter", () => {
    // Navigate to A1 (already there by default)
    commands.typeChar(engine, "5");
    expect(engine.getState().editingCell).toEqual({ row: 0, col: 0 });
    expect(engine.getState().editValue).toBe("5");

    // Simulate typing more
    commands.setEditText(engine, "50");
    commands.enter(engine);

    expect(engine.getState().editingCell).toBeNull();
    expect(cellValue(engine, 0, 0)).toBe(50);
  });

  it("should cancel editing with escape", () => {
    engine.setCellInput(0, 0, "original");
    engine.setActiveCell({ row: 0, col: 0 });
    engine.startEditing("changed");
    commands.escape(engine);

    expect(engine.getState().editingCell).toBeNull();
    expect(cellValue(engine, 0, 0)).toBe("original");
  });

  it("should navigate with arrow keys", () => {
    commands.navigate(engine, "right");
    expect(engine.getState().selection.activeCell).toEqual({ row: 0, col: 1 });

    commands.navigate(engine, "down");
    expect(engine.getState().selection.activeCell).toEqual({ row: 1, col: 1 });

    commands.navigate(engine, "left");
    expect(engine.getState().selection.activeCell).toEqual({ row: 1, col: 0 });

    commands.navigate(engine, "up");
    expect(engine.getState().selection.activeCell).toEqual({ row: 0, col: 0 });
  });

  it("should extend selection with shift+arrow", () => {
    commands.navigate(engine, "right", true);
    commands.navigate(engine, "down", true);
    const s = engine.getState();
    expect(s.selection.activeCell).toEqual({ row: 0, col: 0 });
    const range = s.selection.ranges[0];
    expect(range.end).toEqual({ row: 1, col: 1 });
  });

  it("should tab between cells", () => {
    commands.tab(engine);
    expect(engine.getState().selection.activeCell).toEqual({ row: 0, col: 1 });

    commands.tab(engine, true); // shift+tab
    expect(engine.getState().selection.activeCell).toEqual({ row: 0, col: 0 });
  });

  it("enter during editing should move down, shift+enter should move up", () => {
    engine.setActiveCell({ row: 2, col: 0 });
    engine.startEditing("100");
    commands.enter(engine);
    // Active cell should move to row 3
    expect(engine.getState().selection.activeCell).toEqual({ row: 3, col: 0 });
    expect(cellValue(engine, 2, 0)).toBe(100);

    engine.setActiveCell({ row: 3, col: 0 });
    engine.startEditing("200");
    commands.enter(engine, true);
    // Active cell should move up to row 2
    expect(engine.getState().selection.activeCell).toEqual({ row: 2, col: 0 });
  });

  it("should delete selected cells", () => {
    engine.setCellInput(0, 0, "10");
    engine.setCellInput(0, 1, "20");
    engine.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    commands.deleteCells(engine);
    expect(cellValue(engine, 0, 0)).toBeNull();
    expect(cellValue(engine, 0, 1)).toBeNull();
  });

  it("should double-click to edit", () => {
    engine.setCellInput(1, 1, "hello");
    commands.doubleClickCell(engine, { row: 1, col: 1 });
    expect(engine.getState().editingCell).toEqual({ row: 1, col: 1 });
    expect(engine.getState().editValue).toBe("hello");
  });
});

// =========================================================================
// Formula editing with ref clicking
// =========================================================================
describe("formula ref insertion via clicking", () => {
  let engine: SpreadsheetEngine;

  beforeEach(() => {
    engine = createEngine();
    engine.setCellInput(1, 1, "42"); // B2 = 42
  });

  it("should insert a cell ref when clicking during formula editing", () => {
    engine.setActiveCell({ row: 0, col: 0 }); // A1
    engine.startEditing("=");

    // Click B2 — should insert ref
    commands.clickCell(engine, { row: 1, col: 1 });
    expect(engine.getState().editValue).toBe("=B2");
    expect(engine.getState().formulaRefAnchor).toEqual({ row: 1, col: 1 });

    // Finish ref and commit
    engine.finishFormulaRef();
    commands.enter(engine);
    expect(cellValue(engine, 0, 0)).toBe(42);
  });

  it("should insert a range ref when dragging during formula editing", () => {
    engine.setCellInput(2, 1, "8"); // B3 = 8

    engine.setActiveCell({ row: 0, col: 0 }); // A1
    engine.startEditing("=SUM(");

    // Click B2, drag to B3
    commands.clickCell(engine, { row: 1, col: 1 });
    commands.dragTo(engine, { row: 2, col: 1 }, true);
    expect(engine.getState().editValue).toBe("=SUM(B2:B3");

    commands.releaseMouse(engine, true);
    expect(engine.getState().formulaRefAnchor).toBeNull();

    // Type closing paren and commit
    commands.setEditText(engine, "=SUM(B2:B3)");
    commands.enter(engine);
    expect(cellValue(engine, 0, 0)).toBe(50); // 42 + 8
  });

  it("should insert multiple refs by clicking different cells", () => {
    engine.setCellInput(2, 0, "10"); // A3 = 10

    engine.setActiveCell({ row: 0, col: 0 }); // A1
    engine.startEditing("=");

    // Click B2
    commands.clickCell(engine, { row: 1, col: 1 });
    expect(engine.getState().editValue).toBe("=B2");
    engine.finishFormulaRef();

    // Type "+"
    commands.setEditText(engine, "=B2+");

    // Click A3
    commands.clickCell(engine, { row: 2, col: 0 });
    expect(engine.getState().editValue).toBe("=B2+A3");
    engine.finishFormulaRef();

    commands.enter(engine);
    expect(cellValue(engine, 0, 0)).toBe(52); // 42 + 10
  });

  it("should insert a cell ref when formula editing starts with plus shorthand", () => {
    engine.setActiveCell({ row: 0, col: 0 }); // A1
    engine.startEditing("+");

    commands.clickCell(engine, { row: 1, col: 1 });
    expect(engine.getState().editValue).toBe("+B2");
    expect(engine.getState().formulaRefAnchor).toEqual({ row: 1, col: 1 });

    engine.finishFormulaRef();
    commands.enter(engine);

    const s = engine.getState();
    expect(engine.getCellData(s.activeSheetId, 0, 0)?.input).toBe("=B2");
    expect(cellValue(engine, 0, 0)).toBe(42);
  });
});

// =========================================================================
// Formula editing with arrow-key ref insertion
// =========================================================================
describe("formula ref insertion via arrow keys", () => {
  let engine: SpreadsheetEngine;

  beforeEach(() => {
    engine = createEngine();
    engine.setCellInput(0, 0, "5");  // A1 = 5
    engine.setCellInput(1, 0, "10"); // A2 = 10
    engine.setCellInput(2, 0, "15"); // A3 = 15
  });

  it("should insert ref on arrow key when at ref insert point", () => {
    engine.setActiveCell({ row: 3, col: 0 }); // A4
    engine.startEditing("=");

    // Press up arrow — should insert ref to A3
    commands.navigate(engine, "up");
    expect(engine.getState().editValue).toBe("=A3");
    expect(engine.getState().formulaRefAnchor).toEqual({ row: 2, col: 0 });
  });

  it("should move ref on subsequent arrow presses", () => {
    engine.setActiveCell({ row: 3, col: 0 }); // A4
    engine.startEditing("=");

    commands.navigate(engine, "up"); // A3
    expect(engine.getState().editValue).toBe("=A3");

    commands.navigate(engine, "up"); // A2
    expect(engine.getState().editValue).toBe("=A2");

    commands.navigate(engine, "up"); // A1
    expect(engine.getState().editValue).toBe("=A1");
  });

  it("should extend ref to range with shift+arrow", () => {
    engine.setActiveCell({ row: 3, col: 0 }); // A4
    engine.startEditing("=SUM(");

    commands.navigate(engine, "up"); // A3
    expect(engine.getState().editValue).toBe("=SUM(A3");

    commands.navigate(engine, "up", true); // extend to A3:A2 (anchor:current)
    expect(engine.getState().editValue).toBe("=SUM(A3:A2");

    commands.navigate(engine, "up", true); // extend to A3:A1
    expect(engine.getState().editValue).toBe("=SUM(A3:A1");

    // Finish ref, close paren, commit
    engine.finishFormulaRef();
    commands.setEditText(engine, "=SUM(A3:A1)");
    commands.enter(engine);
    expect(cellValue(engine, 3, 0)).toBe(30); // 5+10+15
  });

  it("should insert refs on arrow keys when formula editing starts with plus shorthand", () => {
    engine.setActiveCell({ row: 3, col: 0 }); // A4
    engine.startEditing("+");

    commands.navigate(engine, "up");
    expect(engine.getState().editValue).toBe("+A3");
    expect(engine.getState().formulaRefAnchor).toEqual({ row: 2, col: 0 });

    engine.finishFormulaRef();
    commands.enter(engine);

    const s = engine.getState();
    expect(engine.getCellData(s.activeSheetId, 3, 0)?.input).toBe("=A3");
    expect(cellValue(engine, 3, 0)).toBe(15);
  });
});

// =========================================================================
// Cross-sheet references
// =========================================================================
describe("cross-sheet references", () => {
  let engine: SpreadsheetEngine;

  beforeEach(() => {
    engine = createEngine();
  });

  it("should evaluate cross-sheet formula", () => {
    const s = engine.getState();
    const sheet1Id = s.activeSheetId;

    // Set A1 on Sheet1
    engine.setCellInput(0, 0, "100");

    // Add Sheet2
    engine.addSheet();
    const s2 = engine.getState();
    const sheet2Id = s2.activeSheetId;
    expect(sheet2Id).not.toBe(sheet1Id);

    // Set A1 on Sheet2 to reference Sheet1!A1
    engine.setCellInput(0, 0, "=Sheet1!A1");
    expect(cellValue(engine, 0, 0)).toBe(100);
  });

  it("should insert cross-sheet ref when clicking cell on different sheet during formula edit", () => {
    const s = engine.getState();
    const sheet1Id = s.activeSheetId;

    engine.setCellInput(0, 0, "50");

    // Add Sheet2
    engine.addSheet();
    const sheet2Id = engine.getState().activeSheetId;

    // Start editing on Sheet2
    engine.setActiveCell({ row: 0, col: 0 });
    engine.startEditing("=");

    // Switch to Sheet1 view (formula mode keeps editing on Sheet2)
    engine.setActiveSheet(sheet1Id);
    expect(engine.getState().activeSheetId).toBe(sheet1Id);
    expect(engine.getState().editingSheetId).toBe(sheet2Id);

    // Click A1 on Sheet1
    engine.insertFormulaRef({ row: 0, col: 0 });
    expect(engine.getState().editValue).toBe("=Sheet1!A1");

    engine.finishFormulaRef();
    engine.commitEdit();

    // Should have resolved the cross-sheet ref
    expect(engine.getCellData(sheet2Id, 0, 0)?.value).toBe(50);
  });

  it("should keep cross-sheet refs working when a referenced sheet is renamed", () => {
    const sheet1Id = engine.getState().activeSheetId;
    engine.setCellInput(0, 0, "100");

    engine.addSheet();
    const sheet2Id = engine.getState().activeSheetId;
    engine.setCellInput(0, 0, "=Sheet1!A1");

    engine.renameSheet(sheet1Id, "Input Data");

    const cell = engine.getCellData(sheet2Id, 0, 0);
    expect(cell?.input).toBe("='Input Data'!A1");
    expect(cell?.value).toBe(100);
  });

  it("should reject duplicate sheet names so refs stay unambiguous", () => {
    const sheet1Id = engine.getState().activeSheetId;
    engine.setCellInput(0, 0, "1");

    engine.addSheet();
    const sheet2Id = engine.getState().activeSheetId;
    engine.setCellInput(0, 0, "2");

    engine.addSheet();
    const sheet3Id = engine.getState().activeSheetId;
    engine.setCellInput(0, 0, "=Sheet1!A1");

    engine.renameSheet(sheet2Id, "Sheet1");

    expect(engine.getState().sheets[sheet2Id].name).toBe("Sheet2");
    expect(engine.getCellData(sheet3Id, 0, 0)?.value).toBe(1);
    expect(engine.getState().sheets[sheet1Id].name).toBe("Sheet1");
  });

  it("should quote cross-sheet refs for sheet names with spaces during ref insertion", () => {
    const sheet1Id = engine.getState().activeSheetId;
    engine.renameSheet(sheet1Id, "Input Data");
    engine.setCellInput(0, 0, "50");

    engine.addSheet();
    const sheet2Id = engine.getState().activeSheetId;
    engine.setActiveCell({ row: 0, col: 0 });
    engine.startEditing("=");

    engine.setActiveSheet(sheet1Id);
    engine.insertFormulaRef({ row: 0, col: 0 });
    expect(engine.getState().editValue).toBe("='Input Data'!A1");

    engine.finishFormulaRef();
    engine.commitEdit();

    expect(engine.getCellData(sheet2Id, 0, 0)?.value).toBe(50);
  });
});

// =========================================================================
// Undo / Redo
// =========================================================================
describe("undo and redo", () => {
  let engine: SpreadsheetEngine;

  beforeEach(() => {
    engine = createEngine();
  });

  it("should undo a cell edit", () => {
    engine.setCellInput(0, 0, "hello");
    expect(cellValue(engine, 0, 0)).toBe("hello");

    commands.shortcutUndo(engine);
    expect(cellValue(engine, 0, 0)).toBeNull();
  });

  it("should redo an undone edit", () => {
    engine.setCellInput(0, 0, "hello");
    commands.shortcutUndo(engine);
    commands.shortcutRedo(engine);
    expect(cellValue(engine, 0, 0)).toBe("hello");
  });

  it("should undo multiple edits in reverse order", () => {
    engine.setCellInput(0, 0, "first");
    engine.setCellInput(0, 1, "second");

    commands.shortcutUndo(engine);
    expect(cellValue(engine, 0, 1)).toBeNull();
    expect(cellValue(engine, 0, 0)).toBe("first");

    commands.shortcutUndo(engine);
    expect(cellValue(engine, 0, 0)).toBeNull();
  });

  it("should undo a clear operation", () => {
    engine.setCellInput(0, 0, "keep");
    engine.setActiveCell({ row: 0, col: 0 });
    commands.deleteCells(engine);
    expect(cellValue(engine, 0, 0)).toBeNull();

    commands.shortcutUndo(engine);
    expect(cellValue(engine, 0, 0)).toBe("keep");
  });
});

// =========================================================================
// Copy / Paste
// =========================================================================
describe("copy and paste", () => {
  let engine: SpreadsheetEngine;

  beforeEach(() => {
    engine = createEngine();
  });

  it("should copy and paste a single cell", () => {
    engine.setCellInput(0, 0, "42");
    engine.setActiveCell({ row: 0, col: 0 });
    commands.shortcutCopy(engine);

    engine.setActiveCell({ row: 2, col: 2 });
    commands.shortcutPaste(engine);
    expect(cellValue(engine, 2, 2)).toBe(42);
    // Original still intact
    expect(cellValue(engine, 0, 0)).toBe(42);
  });

  it("should cut and paste a single cell", () => {
    engine.setCellInput(0, 0, "42");
    engine.setActiveCell({ row: 0, col: 0 });
    commands.shortcutCut(engine);

    engine.setActiveCell({ row: 2, col: 2 });
    commands.shortcutPaste(engine);
    expect(cellValue(engine, 2, 2)).toBe(42);
    // Source cleared
    expect(cellValue(engine, 0, 0)).toBeNull();
  });

  it("should cut and paste across sheets", () => {
    const sheet1Id = engine.getState().activeSheetId;
    engine.setCellInput(0, 0, "42");
    engine.setActiveCell({ row: 0, col: 0 });
    commands.shortcutCut(engine);

    engine.addSheet();
    const sheet2Id = engine.getState().activeSheetId;
    engine.setActiveCell({ row: 2, col: 2 });
    commands.shortcutPaste(engine);

    expect(engine.getCellData(sheet2Id, 2, 2)?.value).toBe(42);
    expect(engine.getCellData(sheet1Id, 0, 0)).toBeUndefined();
  });

  it("should copy and paste a range", () => {
    engine.setCellInput(0, 0, "A");
    engine.setCellInput(0, 1, "B");
    engine.setCellInput(1, 0, "C");
    engine.setCellInput(1, 1, "D");
    engine.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    commands.shortcutCopy(engine);

    engine.setActiveCell({ row: 3, col: 3 });
    commands.shortcutPaste(engine);
    expect(cellValue(engine, 3, 3)).toBe("A");
    expect(cellValue(engine, 3, 4)).toBe("B");
    expect(cellValue(engine, 4, 3)).toBe("C");
    expect(cellValue(engine, 4, 4)).toBe("D");
  });

  it("should dismiss the clipboard overlay on escape without clearing paste data", () => {
    engine.setCellInput(0, 0, "42");
    engine.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    commands.shortcutCopy(engine);

    expect(engine.getState().showClipboardOverlay).toBe(true);
    commands.escape(engine);
    expect(engine.getState().showClipboardOverlay).toBe(false);
    expect(engine.getState().clipboardMode).toBe("copy");
    expect(engine.getState().clipboard).not.toBeNull();

    engine.setActiveCell({ row: 1, col: 1 });
    commands.shortcutPaste(engine);
    expect(cellValue(engine, 1, 1)).toBe(42);
  });

  it("should dismiss the clipboard overlay when starting a new edit", () => {
    engine.setCellInput(0, 0, "42");
    engine.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    commands.shortcutCopy(engine);

    expect(engine.getState().showClipboardOverlay).toBe(true);
    engine.setActiveCell({ row: 2, col: 2 });
    engine.startEditing();

    expect(engine.getState().showClipboardOverlay).toBe(false);
    expect(engine.getState().clipboardMode).toBe("copy");
    expect(engine.getState().clipboard).not.toBeNull();
  });

  it("should dismiss the clipboard overlay on the next navigation command", () => {
    engine.setCellInput(0, 0, "42");
    engine.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    commands.shortcutCopy(engine);

    expect(engine.getState().showClipboardOverlay).toBe(true);
    commands.navigate(engine, "right");

    expect(engine.getState().showClipboardOverlay).toBe(false);
    expect(engine.getState().clipboardMode).toBe("copy");
    expect(engine.getState().clipboard).not.toBeNull();
  });

  it("should dismiss the clipboard overlay after paste but keep copied data available", () => {
    engine.setCellInput(0, 0, "42");
    engine.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    commands.shortcutCopy(engine);

    expect(engine.getState().showClipboardOverlay).toBe(true);
    commands.shortcutPaste(engine);

    expect(engine.getState().showClipboardOverlay).toBe(false);
    expect(engine.getState().clipboardMode).toBe("copy");
    expect(engine.getState().clipboard).not.toBeNull();

    engine.setActiveCell({ row: 1, col: 1 });
    commands.shortcutPaste(engine);
    expect(cellValue(engine, 1, 1)).toBe(42);
  });

  it("should shift relative formula refs on copy-paste while keeping absolute refs fixed", () => {
    engine.setCellInput(0, 0, "10");
    engine.setCellInput(0, 1, "20");
    engine.setCellInput(1, 0, "30");
    engine.setCellInput(3, 3, "=A1+$A1+A$1+$A$1");
    engine.setSelection({ row: 3, col: 3 }, { row: 3, col: 3 });
    commands.shortcutCopy(engine);

    engine.setActiveCell({ row: 4, col: 4 });
    commands.shortcutPaste(engine);

    const s = engine.getState();
    expect(engine.getCellData(s.activeSheetId, 4, 4)?.input).toBe("=B2+$A2+B$1+$A$1");
  });

  it("should clear destination cells when copied blanks are pasted", () => {
    const sheetId = engine.getState().activeSheetId;
    engine.setCellInput(0, 0, "1");
    engine.setCellInput(0, 2, "old");
    engine.setCellInput(0, 3, "old");
    engine.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    commands.shortcutCopy(engine);

    engine.setActiveCell({ row: 0, col: 2 });
    commands.shortcutPaste(engine);

    expect(cellValue(engine, 0, 2)).toBe(1);
    expect(cellValue(engine, 0, 3)).toBeNull();
    expect(engine.getCellData(sheetId, 0, 3)).toBeUndefined();
  });

  it("should export displayed values as TSV and paste quoted TSV text", () => {
    engine.setCellInput(0, 0, "=1+1");
    engine.setCellInput(0, 1, "hello\tworld");
    engine.setCellInput(1, 0, "line1\nline2");
    engine.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });

    expect(engine.copySelectionAsTSV()).toBe("2\t\"hello\tworld\"\n\"line1\nline2\"\t");

    engine.setActiveCell({ row: 3, col: 3 });
    engine.pasteText("1\t\"hello\tworld\"\n\"line1\nline2\"\t=1+1");

    const s = engine.getState();
    expect(engine.getCellData(s.activeSheetId, 3, 3)?.value).toBe(1);
    expect(engine.getCellData(s.activeSheetId, 3, 4)?.value).toBe("hello\tworld");
    expect(engine.getCellData(s.activeSheetId, 4, 3)?.value).toBe("line1\nline2");
    expect(engine.getCellData(s.activeSheetId, 4, 4)?.input).toBe("=1+1");
    expect(engine.getCellData(s.activeSheetId, 4, 4)?.value).toBe(2);
  });

  it("should turn shifted refs that move above row 1 or left of column A into #REF!", () => {
    engine.setCellInput(0, 1, "=A1");
    engine.setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
    commands.shortcutCopy(engine);

    engine.setActiveCell({ row: 0, col: 0 });
    commands.shortcutPaste(engine);

    const s = engine.getState();
    const pasted = engine.getCellData(s.activeSheetId, 0, 0);
    expect(pasted?.input).toBe("=#REF!");
    expect(pasted?.value).toBeInstanceOf(SpreadsheetError);
    expect((pasted?.value as SpreadsheetError).type).toBe(ErrorType.REF);
  });

  it("should turn invalid shifted ranges into #REF! instead of clamping", () => {
    engine.setCellInput(0, 0, "1");
    engine.setCellInput(0, 1, "2");
    engine.setCellInput(1, 1, "=SUM(A1:B1)");
    engine.setSelection({ row: 1, col: 1 }, { row: 1, col: 1 });
    commands.shortcutCopy(engine);

    engine.setActiveCell({ row: 1, col: 0 });
    commands.shortcutPaste(engine);

    const s = engine.getState();
    const pasted = engine.getCellData(s.activeSheetId, 1, 0);
    expect(pasted?.input).toBe("=SUM(#REF!)");
    expect(pasted?.value).toBeInstanceOf(SpreadsheetError);
    expect((pasted?.value as SpreadsheetError).type).toBe(ErrorType.REF);
  });
});

// =========================================================================
// Autofill
// =========================================================================
describe("autofill", () => {
  let engine: SpreadsheetEngine;

  beforeEach(() => {
    engine = createEngine();
  });

  it("should extend formulas downward with shifted relative refs", () => {
    engine.setCellInput(0, 0, "10");
    engine.setCellInput(1, 0, "20");
    engine.setCellInput(2, 0, "30");
    engine.setCellInput(0, 1, "=A1");
    engine.setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });

    commands.autofillTo(engine, { row: 2, col: 1 });

    const s = engine.getState();
    expect(engine.getCellData(s.activeSheetId, 1, 1)?.input).toBe("=A2");
    expect(engine.getCellData(s.activeSheetId, 2, 1)?.input).toBe("=A3");
    expect(cellValue(engine, 1, 1)).toBe(20);
    expect(cellValue(engine, 2, 1)).toBe(30);
    expect(s.selection.ranges[0].end).toEqual({ row: 2, col: 1 });
  });

  it("should extend an arithmetic series when dragging down", () => {
    engine.setCellInput(0, 0, "1");
    engine.setCellInput(1, 0, "2");
    engine.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });

    commands.autofillTo(engine, { row: 4, col: 0 });

    expect(cellValue(engine, 2, 0)).toBe(3);
    expect(cellValue(engine, 3, 0)).toBe(4);
    expect(cellValue(engine, 4, 0)).toBe(5);
  });

  it("should repeat patterns and clear copied blanks when dragging right", () => {
    const sheetId = engine.getState().activeSheetId;
    engine.setCellInput(0, 0, "keep");
    engine.setCellInput(0, 2, "old");
    engine.setCellInput(0, 3, "old");
    engine.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });

    commands.autofillTo(engine, { row: 0, col: 3 });

    expect(cellValue(engine, 0, 2)).toBe("keep");
    expect(cellValue(engine, 0, 3)).toBeNull();
    expect(engine.getCellData(sheetId, 0, 3)).toBeUndefined();
  });

  it("should undo an autofill operation", () => {
    engine.setCellInput(0, 0, "1");
    engine.setCellInput(1, 0, "2");
    engine.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });

    commands.autofillTo(engine, { row: 3, col: 0 });
    commands.shortcutUndo(engine);

    expect(cellValue(engine, 2, 0)).toBeNull();
    expect(cellValue(engine, 3, 0)).toBeNull();
  });
});

// =========================================================================
// Selection
// =========================================================================
describe("selection", () => {
  let engine: SpreadsheetEngine;

  beforeEach(() => {
    engine = createEngine();
  });

  it("should select a single cell on click", () => {
    commands.clickCell(engine, { row: 3, col: 2 });
    const s = engine.getState();
    expect(s.selection.activeCell).toEqual({ row: 3, col: 2 });
    expect(s.selection.ranges).toHaveLength(1);
    expect(s.selection.ranges[0].start).toEqual({ row: 3, col: 2 });
    expect(s.selection.ranges[0].end).toEqual({ row: 3, col: 2 });
  });

  it("should extend selection with shift+click", () => {
    commands.clickCell(engine, { row: 1, col: 1 });
    commands.clickCell(engine, { row: 3, col: 3 }, true);
    const s = engine.getState();
    expect(s.selection.activeCell).toEqual({ row: 1, col: 1 });
    expect(s.selection.ranges[0].end).toEqual({ row: 3, col: 3 });
  });

  it("should clamp navigation to grid bounds", () => {
    // At top-left corner, press up and left
    commands.navigate(engine, "up");
    commands.navigate(engine, "left");
    expect(engine.getState().selection.activeCell).toEqual({ row: 0, col: 0 });

    // Navigate to bottom-right
    for (let i = 0; i < 25; i++) commands.navigate(engine, "right");
    for (let i = 0; i < 25; i++) commands.navigate(engine, "down");
    const s = engine.getState();
    expect(s.selection.activeCell.row).toBe(19); // rows=20
    expect(s.selection.activeCell.col).toBe(9);  // cols=10
  });
});

// =========================================================================
// Formatting
// =========================================================================
describe("formatting", () => {
  let engine: SpreadsheetEngine;

  beforeEach(() => {
    engine = createEngine();
  });

  it("should toggle bold on selected cells", () => {
    engine.setCellInput(0, 0, "text");
    engine.setActiveCell({ row: 0, col: 0 });
    commands.shortcutBold(engine);
    const s = engine.getState();
    const cell = engine.getCellData(s.activeSheetId, 0, 0);
    expect(cell?.format?.bold).toBe(true);

    // Toggle off
    commands.shortcutBold(engine);
    const cell2 = engine.getCellData(s.activeSheetId, 0, 0);
    expect(cell2?.format?.bold).toBe(false);
  });

  it("should toggle italic on selected cells", () => {
    engine.setCellInput(0, 0, "text");
    engine.setActiveCell({ row: 0, col: 0 });
    commands.shortcutItalic(engine);
    const s = engine.getState();
    const cell = engine.getCellData(s.activeSheetId, 0, 0);
    expect(cell?.format?.italic).toBe(true);
  });
});

// =========================================================================
// Sheet management
// =========================================================================
describe("sheet management", () => {
  let engine: SpreadsheetEngine;

  beforeEach(() => {
    engine = createEngine();
  });

  it("should add a new sheet", () => {
    const before = engine.getState().sheetOrder.length;
    engine.addSheet();
    expect(engine.getState().sheetOrder.length).toBe(before + 1);
  });

  it("should remove a sheet", () => {
    engine.addSheet();
    const s = engine.getState();
    expect(s.sheetOrder.length).toBe(2);
    engine.removeSheet(s.sheetOrder[1]);
    expect(engine.getState().sheetOrder.length).toBe(1);
  });

  it("should not remove the last sheet", () => {
    const s = engine.getState();
    engine.removeSheet(s.sheetOrder[0]);
    expect(engine.getState().sheetOrder.length).toBe(1);
  });

  it("should rename a sheet", () => {
    const s = engine.getState();
    engine.renameSheet(s.sheetOrder[0], "MySheet");
    expect(engine.getState().sheets[s.sheetOrder[0]].name).toBe("MySheet");
  });

  it("should switch sheets", () => {
    engine.addSheet();
    const s = engine.getState();
    const [first] = s.sheetOrder;
    engine.setActiveSheet(first);
    expect(engine.getState().activeSheetId).toBe(first);
  });

  it("should notify listeners after recalculating formulas for removed sheets", () => {
    const sheet1Id = engine.getState().activeSheetId;
    engine.setCellInput(0, 0, "123");

    engine.addSheet();
    const sheet2Id = engine.getState().activeSheetId;
    engine.setCellInput(0, 0, "=Sheet1!A1");

    const seen: string[] = [];
    engine.subscribe(() => {
      seen.push(String(engine.getCellData(sheet2Id, 0, 0)?.value));
    });

    engine.removeSheet(sheet1Id);

    expect(seen[seen.length - 1]).toBe("#REF!");
  });
});

// =========================================================================
// SUM and other functions
// =========================================================================
describe("built-in functions", () => {
  let engine: SpreadsheetEngine;

  beforeEach(() => {
    engine = createEngine();
  });

  it("should evaluate SUM", () => {
    engine.setCellInput(0, 0, "1");
    engine.setCellInput(1, 0, "2");
    engine.setCellInput(2, 0, "3");
    engine.setCellInput(3, 0, "=SUM(A1:A3)");
    expect(cellValue(engine, 3, 0)).toBe(6);
  });

  it("should evaluate AVERAGE", () => {
    engine.setCellInput(0, 0, "10");
    engine.setCellInput(1, 0, "20");
    engine.setCellInput(2, 0, "=AVERAGE(A1:A2)");
    expect(cellValue(engine, 2, 0)).toBe(15);
  });

  it("should evaluate IF", () => {
    engine.setCellInput(0, 0, "10");
    engine.setCellInput(0, 1, '=IF(A1>5,"big","small")');
    expect(cellValue(engine, 0, 1)).toBe("big");

    engine.setCellInput(0, 0, "2");
    expect(cellValue(engine, 0, 1)).toBe("small");
  });

  it("should evaluate nested formulas", () => {
    engine.setCellInput(0, 0, "4");
    engine.setCellInput(0, 1, "9");
    engine.setCellInput(0, 2, "=SUM(A1,B1)*2");
    expect(cellValue(engine, 0, 2)).toBe(26);
  });
});

// =========================================================================
// Listener / subscribe
// =========================================================================
describe("engine subscribe", () => {
  it("should notify listeners on state change", () => {
    const engine = createEngine();
    let count = 0;
    engine.subscribe(() => count++);

    engine.setActiveCell({ row: 1, col: 1 });
    expect(count).toBeGreaterThan(0);
  });

  it("should unsubscribe correctly", () => {
    const engine = createEngine();
    let count = 0;
    const unsub = engine.subscribe(() => count++);

    engine.setActiveCell({ row: 1, col: 1 });
    const afterFirst = count;

    unsub();
    engine.setActiveCell({ row: 2, col: 2 });
    expect(count).toBe(afterFirst);
  });
});

// =========================================================================
// End-to-end: realistic workflow
// =========================================================================
describe("realistic workflow", () => {
  it("should build a small budget sheet and verify totals", () => {
    const engine = createEngine();

    // Enter some data
    engine.setCellInput(0, 0, "Rent");
    engine.setCellInput(0, 1, "1200");
    engine.setCellInput(1, 0, "Food");
    engine.setCellInput(1, 1, "400");
    engine.setCellInput(2, 0, "Transport");
    engine.setCellInput(2, 1, "150");
    engine.setCellInput(3, 0, "Total");
    engine.setCellInput(3, 1, "=SUM(B1:B3)");

    expect(cellValue(engine, 3, 1)).toBe(1750);

    // Update a value
    engine.setCellInput(1, 1, "500");
    expect(cellValue(engine, 3, 1)).toBe(1850);

    // Undo
    engine.undo();
    expect(cellValue(engine, 3, 1)).toBe(1750);

    // Redo
    engine.redo();
    expect(cellValue(engine, 3, 1)).toBe(1850);
  });

  it("should build formulas interactively using click-to-insert", () => {
    const engine = createEngine();

    // Enter data
    engine.setCellInput(0, 0, "10"); // A1
    engine.setCellInput(1, 0, "20"); // A2

    // Navigate to A3 and start a SUM formula by typing
    engine.setActiveCell({ row: 2, col: 0 });
    commands.typeChar(engine, "=");
    commands.setEditText(engine, "=SUM(");

    // Click A1 to start range
    commands.clickCell(engine, { row: 0, col: 0 });
    expect(engine.getState().editValue).toBe("=SUM(A1");

    // Drag to A2 to make range
    commands.dragTo(engine, { row: 1, col: 0 }, true);
    expect(engine.getState().editValue).toBe("=SUM(A1:A2");

    // Release mouse
    commands.releaseMouse(engine, true);

    // Type closing paren
    commands.setEditText(engine, "=SUM(A1:A2)");

    // Commit
    commands.enter(engine);

    expect(cellValue(engine, 2, 0)).toBe(30);
  });
});
