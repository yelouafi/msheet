import { beforeEach, describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "../SpreadsheetEngine";
import { ErrorType, SpreadsheetError } from "../core/errors";

function createEngine() {
  return new SpreadsheetEngine({ persistence: null, rows: 20, cols: 10 });
}

function cellValue(engine: SpreadsheetEngine, row: number, col: number) {
  const s = engine.getState();
  return engine.getCellData(s.activeSheetId, row, col)?.value ?? null;
}

describe("SpreadsheetEngine cell evaluation", () => {
  let engine: SpreadsheetEngine;

  beforeEach(() => {
    engine = createEngine();
  });

  it("sets scalar cell values", () => {
    engine.setCellInput(0, 0, "42");
    engine.setCellInput(0, 1, "hello");
    engine.setCellInput(0, 2, "TRUE");

    expect(cellValue(engine, 0, 0)).toBe(42);
    expect(cellValue(engine, 0, 1)).toBe("hello");
    expect(cellValue(engine, 0, 2)).toBe(true);
  });

  it("clears a cell when the input becomes empty", () => {
    engine.setCellInput(0, 0, "42");
    engine.setCellInput(0, 0, "");

    const s = engine.getState();
    expect(engine.getCellData(s.activeSheetId, 0, 0)).toBeUndefined();
  });

  it("evaluates formulas and recalculates dependencies", () => {
    engine.setCellInput(0, 0, "10");
    engine.setCellInput(0, 1, "20");
    engine.setCellInput(0, 2, "=A1+B1");
    expect(cellValue(engine, 0, 2)).toBe(30);

    engine.setCellInput(0, 0, "5");
    expect(cellValue(engine, 0, 2)).toBe(25);
  });

  it("treats a leading plus as formula shorthand and canonicalizes storage", () => {
    engine.setCellInput(0, 0, "10");
    engine.setCellInput(0, 1, "20");
    engine.setCellInput(0, 2, "+A1+B1");

    const s = engine.getState();
    expect(engine.getCellData(s.activeSheetId, 0, 2)?.input).toBe("=A1+B1");
    expect(cellValue(engine, 0, 2)).toBe(30);
  });

  it("detects circular references", () => {
    engine.setCellInput(0, 0, "=B1");
    engine.setCellInput(0, 1, "=A1");

    expect(cellValue(engine, 0, 0)).toBeInstanceOf(SpreadsheetError);
  });
});

describe("SpreadsheetEngine direct formula editing APIs", () => {
  let engine: SpreadsheetEngine;

  beforeEach(() => {
    engine = createEngine();
  });

  it("inserts a single cell reference through the engine edit API", () => {
    engine.setCellInput(1, 1, "42");
    engine.setActiveCell({ row: 0, col: 0 });
    engine.startEditing("=");

    engine.insertFormulaRef({ row: 1, col: 1 });
    expect(engine.getState().editValue).toBe("=B2");
    expect(engine.getState().formulaRefAnchor).toEqual({ row: 1, col: 1 });

    engine.finishFormulaRef();
    engine.commitEdit();
    expect(cellValue(engine, 0, 0)).toBe(42);
  });

  it("extends a range reference through the engine edit API", () => {
    engine.setCellInput(1, 1, "42");
    engine.setCellInput(2, 1, "8");
    engine.setActiveCell({ row: 0, col: 0 });
    engine.startEditing("=SUM(");

    engine.insertFormulaRef({ row: 1, col: 1 });
    engine.extendFormulaRef({ row: 2, col: 1 });
    expect(engine.getState().editValue).toBe("=SUM(B2:B3");

    engine.finishFormulaRef();
    engine.setEditValue("=SUM(B2:B3)");
    engine.commitEdit();
    expect(cellValue(engine, 0, 0)).toBe(50);
  });

  it("moves formula refs with the direct engine ref-movement API", () => {
    engine.setCellInput(0, 0, "5");
    engine.setCellInput(1, 0, "10");
    engine.setCellInput(2, 0, "15");
    engine.setActiveCell({ row: 3, col: 0 });
    engine.startEditing("+");

    engine.moveFormulaRef(-1, 0, false);
    expect(engine.getState().editValue).toBe("+A3");

    engine.moveFormulaRef(-1, 0, true);
    expect(engine.getState().editValue).toBe("+A3:A2");

    engine.finishFormulaRef();
    engine.commitEdit();

    const s = engine.getState();
    expect(engine.getCellData(s.activeSheetId, 3, 0)?.input).toBe("=A3:A2");
  });

  it("supports building multi-reference formulas through successive engine ref inserts", () => {
    engine.setCellInput(1, 1, "42");
    engine.setCellInput(2, 0, "10");
    engine.setActiveCell({ row: 0, col: 0 });
    engine.startEditing("=");

    engine.insertFormulaRef({ row: 1, col: 1 });
    engine.finishFormulaRef();
    engine.setEditValue("=B2+");
    engine.setEditCursorPos(4);

    engine.insertFormulaRef({ row: 2, col: 0 });
    expect(engine.getState().editValue).toBe("=B2+A3");

    engine.finishFormulaRef();
    engine.commitEdit();
    expect(cellValue(engine, 0, 0)).toBe(52);
  });
});

describe("SpreadsheetEngine cross-sheet references", () => {
  let engine: SpreadsheetEngine;

  beforeEach(() => {
    engine = createEngine();
  });

  it("evaluates cross-sheet formulas", () => {
    const sheet1Id = engine.getState().activeSheetId;
    engine.setCellInput(0, 0, "100");

    engine.addSheet();
    const sheet2Id = engine.getState().activeSheetId;
    expect(sheet2Id).not.toBe(sheet1Id);

    engine.setCellInput(0, 0, "=Sheet1!A1");
    expect(engine.getCellData(sheet2Id, 0, 0)?.value).toBe(100);
  });

  it("preserves refs when a referenced sheet is renamed", () => {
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

  it("rejects duplicate sheet names so refs stay unambiguous", () => {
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

  it("quotes sheet names with spaces when inserting refs through the engine", () => {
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

describe("SpreadsheetEngine history and clipboard", () => {
  let engine: SpreadsheetEngine;

  beforeEach(() => {
    engine = createEngine();
  });

  it("undos and redoes direct cell edits", () => {
    engine.setCellInput(0, 0, "hello");
    expect(cellValue(engine, 0, 0)).toBe("hello");

    engine.undo();
    expect(cellValue(engine, 0, 0)).toBeNull();

    engine.redo();
    expect(cellValue(engine, 0, 0)).toBe("hello");
  });

  it("copies and pastes a single cell", () => {
    engine.setCellInput(0, 0, "42");
    engine.setActiveCell({ row: 0, col: 0 });
    engine.copy();

    engine.setActiveCell({ row: 2, col: 2 });
    engine.paste();

    expect(cellValue(engine, 2, 2)).toBe(42);
    expect(cellValue(engine, 0, 0)).toBe(42);
  });

  it("cuts and pastes across sheets", () => {
    const sheet1Id = engine.getState().activeSheetId;
    engine.setCellInput(0, 0, "42");
    engine.setActiveCell({ row: 0, col: 0 });
    engine.cut();

    engine.addSheet();
    const sheet2Id = engine.getState().activeSheetId;
    engine.setActiveCell({ row: 2, col: 2 });
    engine.paste();

    expect(engine.getCellData(sheet2Id, 2, 2)?.value).toBe(42);
    expect(engine.getCellData(sheet1Id, 0, 0)).toBeUndefined();
  });

  it("shifts relative refs on paste while keeping absolute refs fixed", () => {
    engine.setCellInput(0, 0, "10");
    engine.setCellInput(0, 1, "20");
    engine.setCellInput(1, 0, "30");
    engine.setCellInput(3, 3, "=A1+$A1+A$1+$A$1");
    engine.setSelection({ row: 3, col: 3 }, { row: 3, col: 3 });
    engine.copy();

    engine.setActiveCell({ row: 4, col: 4 });
    engine.paste();

    const s = engine.getState();
    expect(engine.getCellData(s.activeSheetId, 4, 4)?.input).toBe("=B2+$A2+B$1+$A$1");
  });

  it("exports displayed values as TSV and pastes quoted TSV text", () => {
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

  it("turns shifted refs that move out of bounds into #REF!", () => {
    engine.setCellInput(0, 1, "=A1");
    engine.setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
    engine.copy();

    engine.setActiveCell({ row: 0, col: 0 });
    engine.paste();

    const s = engine.getState();
    const pasted = engine.getCellData(s.activeSheetId, 0, 0);
    expect(pasted?.input).toBe("=#REF!");
    expect(pasted?.value).toBeInstanceOf(SpreadsheetError);
    expect((pasted?.value as SpreadsheetError).type).toBe(ErrorType.REF);
  });
});

describe("SpreadsheetEngine autofill", () => {
  let engine: SpreadsheetEngine;

  beforeEach(() => {
    engine = createEngine();
  });

  it("extends formulas downward with shifted relative refs", () => {
    engine.setCellInput(0, 0, "10");
    engine.setCellInput(1, 0, "20");
    engine.setCellInput(2, 0, "30");
    engine.setCellInput(0, 1, "=A1");
    engine.setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });

    engine.autofillSelectionTo({ row: 2, col: 1 });

    const s = engine.getState();
    expect(engine.getCellData(s.activeSheetId, 1, 1)?.input).toBe("=A2");
    expect(engine.getCellData(s.activeSheetId, 2, 1)?.input).toBe("=A3");
    expect(cellValue(engine, 1, 1)).toBe(20);
    expect(cellValue(engine, 2, 1)).toBe(30);
    expect(s.selection.ranges[0].end).toEqual({ row: 2, col: 1 });
  });

  it("extends arithmetic series when dragging down", () => {
    engine.setCellInput(0, 0, "1");
    engine.setCellInput(1, 0, "2");
    engine.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });

    engine.autofillSelectionTo({ row: 4, col: 0 });

    expect(cellValue(engine, 2, 0)).toBe(3);
    expect(cellValue(engine, 3, 0)).toBe(4);
    expect(cellValue(engine, 4, 0)).toBe(5);
  });

  it("can undo an autofill operation", () => {
    engine.setCellInput(0, 0, "1");
    engine.setCellInput(1, 0, "2");
    engine.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });

    engine.autofillSelectionTo({ row: 3, col: 0 });
    engine.undo();

    expect(cellValue(engine, 2, 0)).toBeNull();
    expect(cellValue(engine, 3, 0)).toBeNull();
  });
});

describe("SpreadsheetEngine formatting and sheet lifecycle", () => {
  let engine: SpreadsheetEngine;

  beforeEach(() => {
    engine = createEngine();
  });

  it("applies formatting to the current selection", () => {
    engine.setCellInput(0, 0, "text");
    engine.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });

    engine.formatSelectedCells({ bold: true, italic: true });

    const s = engine.getState();
    const cell = engine.getCellData(s.activeSheetId, 0, 0);
    expect(cell?.format).toMatchObject({ bold: true, italic: true });
  });

  it("adds, removes, renames, and switches sheets", () => {
    const firstSheetId = engine.getState().activeSheetId;
    engine.addSheet();

    const secondSheetId = engine.getState().activeSheetId;
    expect(engine.getState().sheetOrder).toHaveLength(2);

    engine.renameSheet(secondSheetId, "Planning");
    expect(engine.getState().sheets[secondSheetId].name).toBe("Planning");

    engine.setActiveSheet(firstSheetId);
    expect(engine.getState().activeSheetId).toBe(firstSheetId);

    engine.removeSheet(secondSheetId);
    expect(engine.getState().sheetOrder).toHaveLength(1);
  });

  it("does not remove the last remaining sheet", () => {
    const onlySheetId = engine.getState().activeSheetId;
    engine.removeSheet(onlySheetId);
    expect(engine.getState().sheetOrder).toHaveLength(1);
  });
});

describe("SpreadsheetEngine subscriptions", () => {
  it("notifies listeners on state changes", () => {
    const engine = createEngine();
    let count = 0;
    engine.subscribe(() => count++);

    engine.setActiveCell({ row: 1, col: 1 });
    expect(count).toBeGreaterThan(0);
  });

  it("recalculates and notifies after removing a referenced sheet", () => {
    const engine = createEngine();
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

  it("unsubscribes listeners correctly", () => {
    const engine = createEngine();
    let count = 0;
    const unsubscribe = engine.subscribe(() => count++);

    engine.setActiveCell({ row: 1, col: 1 });
    const afterFirst = count;

    unsubscribe();
    engine.setActiveCell({ row: 2, col: 2 });
    expect(count).toBe(afterFirst);
  });
});

describe("SpreadsheetEngine realistic workflow", () => {
  it("builds a small budget sheet and keeps totals consistent through history", () => {
    const engine = createEngine();

    engine.setCellInput(0, 0, "Rent");
    engine.setCellInput(0, 1, "1200");
    engine.setCellInput(1, 0, "Food");
    engine.setCellInput(1, 1, "400");
    engine.setCellInput(2, 0, "Transport");
    engine.setCellInput(2, 1, "150");
    engine.setCellInput(3, 0, "Total");
    engine.setCellInput(3, 1, "=SUM(B1:B3)");

    expect(cellValue(engine, 3, 1)).toBe(1750);

    engine.setCellInput(1, 1, "500");
    expect(cellValue(engine, 3, 1)).toBe(1850);

    engine.undo();
    expect(cellValue(engine, 3, 1)).toBe(1750);

    engine.redo();
    expect(cellValue(engine, 3, 1)).toBe(1850);
  });
});
