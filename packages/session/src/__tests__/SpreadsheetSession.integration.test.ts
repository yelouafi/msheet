import { beforeEach, describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { cellKey } from "@msheet/core/cell-address";
import { getEffectiveCellData } from "@msheet/conditional-formatting";
import { getCellBorderStyle } from "@msheet/core/borders";
import { normalizeBounds } from "@msheet/core/bounds";
import type { CellData } from "@msheet/core/types";
import { unwrapCellValue } from "./helpers/cell-values";

function createHarness(
  locale?: string,
  dateOrderPreference?: "browser" | "dmy" | "mdy" | "ymd",
  decimalSeparator?: string,
  thousandsSeparator?: string,
) {
  const engine = new SpreadsheetEngine({
    persistence: null,
    rows: 20,
    cols: 10,
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
  });
  const session = new SpreadsheetSession(engine);
  return { engine, session };
}

function activeSheetId(session: SpreadsheetSession) {
  return session.getState().activeSheetId;
}

function cellValue(
  engine: SpreadsheetEngine,
  session: SpreadsheetSession,
  row: number,
  col: number,
) {
  return unwrapCellValue(
    engine.getCellData(activeSheetId(session), row, col)?.value ?? null,
  );
}

function borderStyle(
  engine: SpreadsheetEngine,
  session: SpreadsheetSession,
  row: number,
  col: number,
  side: "top" | "right" | "bottom" | "left",
) {
  return getCellBorderStyle(
    engine.getState().sheets[activeSheetId(session)]?.borderEdges,
    row,
    col,
    side,
  );
}

function effectiveCell(
  engine: SpreadsheetEngine,
  session: SpreadsheetSession,
  row: number,
  col: number,
) {
  return getEffectiveCellData(
    engine.getState().sheets[activeSheetId(session)],
    { row, col },
    { functionRegistry: engine.getFormulaFunctionRegistry() },
  );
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

    expect(session.getState().editingCell).toEqual({ row: 0, col: 0 });
    expect(session.getState().editValue).toBe("50");
    expect(session.getState()).toMatchObject({
      editorSelectionStart: 2,
      editorSelectionEnd: 2,
    });

    session.commitEdit();
    expect(cellValue(engine, session, 0, 0)).toBe(50);
  });

  it("replaces the selected editor range when inserting text", () => {
    session.startEditing("=SUM()");
    session.setEditorSelection(5, 5);
    session.insertText("A1");

    expect(session.getState().editValue).toBe("=SUM(A1)");
    expect(session.getState()).toMatchObject({
      editorSelectionStart: 7,
      editorSelectionEnd: 7,
    });
  });

  it("commits multiline text as a literal string value", () => {
    session.startEditing("hello");
    session.insertText("\nworld");

    expect(session.getState().editValue).toBe("hello\nworld");
    expect(session.getState()).toMatchObject({
      editorSelectionStart: 11,
      editorSelectionEnd: 11,
    });

    session.commitEdit();

    const cell = engine.getCellData(activeSheetId(session), 0, 0);
    expect(cell?.input).toBe("hello\nworld");
    expect(unwrapCellValue(cell?.value ?? null)).toBe("hello\nworld");
  });

  it("finishes active formula ref insertion before accepting more typed text", () => {
    session.startEditing("=");
    session.insertFormulaRef({ row: 0, col: 0 });
    expect(session.getState().formulaRefAnchor).toEqual({ row: 0, col: 0 });

    session.insertText("+");
    expect(session.getState().formulaRefAnchor).toBeNull();
    expect(session.getState().editValue).toBe("=A1+");
    expect(session.getState()).toMatchObject({
      editorSelectionStart: 4,
      editorSelectionEnd: 4,
    });
  });

  it("resets logical editor selection when editing is cancelled", () => {
    session.startEditing("hello");
    session.setEditorSelection(1, 4);

    session.cancelEdit();

    expect(session.getState().editingCell).toBeNull();
    expect(session.getState()).toMatchObject({
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
    });
  });

  it("serves formula autocomplete and applies a selected suggestion", () => {
    session.startEditing("=SU");
    session.setEditorSelection(3, 3);

    const result = session.getFormulaAutocompleteResult();
    const sumIndex = result?.suggestions.findIndex((suggestion) => suggestion.label === "SUM") ?? -1;

    expect(sumIndex).toBeGreaterThanOrEqual(0);
    expect(session.applyFormulaAutocomplete(sumIndex)).toBe(true);
    expect(session.getState()).toMatchObject({
      editValue: "=SUM(",
      editorSelectionStart: 5,
      editorSelectionEnd: 5,
    });
  });

  it("owns formula assist selection state", () => {
    session.startEditing("=SU");
    session.setEditorSelection(3, 3);

    const result = session.getFormulaAutocompleteResult();
    const sumIndex = result?.suggestions.findIndex((suggestion) => suggestion.label === "SUM") ?? -1;
    expect(sumIndex).toBeGreaterThanOrEqual(0);

    session.setFormulaAutocompleteIndex(sumIndex);
    expect(session.getFormulaAssistState()).toEqual({
      autocompleteIndex: sumIndex,
      signatureOptionIndex: -1,
    });
    expect(session.getFormulaAssistModel().autocomplete).toMatchObject({
      activeIndex: sumIndex,
      result,
    });

    expect(session.applyFormulaAutocomplete()).toBe(true);
    expect(session.getState()).toMatchObject({
      editValue: "=SUM(",
      formulaAutocompleteIndex: -1,
      formulaSignatureOptionIndex: -1,
    });

    session.setFormulaSignatureOptionIndex(2);
    expect(session.getFormulaAssistState()).toEqual({
      autocompleteIndex: -1,
      signatureOptionIndex: 2,
    });
    expect(session.getFormulaAssistModel()).toMatchObject({
      argumentSeparator: ",",
      autocomplete: {
        activeIndex: 0,
        result: null,
      },
    });

    session.setFormulaAutocompleteIndex(0);
    session.setFormulaSignatureOptionIndex(3);
    session.setEditorSelection(5, 5, true);
    expect(session.getFormulaAssistState()).toEqual({
      autocompleteIndex: -1,
      signatureOptionIndex: -1,
    });
  });

  it("handles formula assist keyboard navigation and apply actions", () => {
    session.startEditing("=SU");
    session.setEditorSelection(3, 3);

    const result = session.getFormulaAutocompleteResult();
    expect(result?.suggestions.length).toBeGreaterThan(1);
    session.setFormulaAutocompleteIndex(0);

    expect(session.handleFormulaAssistKey({ key: "ArrowDown" })).toBe(true);
    expect(session.getFormulaAssistState().autocompleteIndex).toBe(1);
    expect(session.handleFormulaAssistKey({ key: "ArrowUp" })).toBe(true);
    expect(session.getFormulaAssistState().autocompleteIndex).toBe(0);
    expect(session.handleFormulaAssistKey({ key: "Escape" })).toBe(true);
    expect(session.getFormulaAssistState().autocompleteIndex).toBe(-1);

    session.setFormulaAutocompleteIndex(0);
    expect(session.handleFormulaAssistKey({ key: "Tab" })).toBe(true);
    expect(session.getState().editValue).toBe("=SUM(");

    session.startEditing("=SUBTOTAL(");
    session.setEditorSelection(10, 10);

    expect(session.handleFormulaAssistKey({ key: "ArrowDown" })).toBe(true);
    expect(session.getFormulaAssistState()).toEqual({
      autocompleteIndex: -1,
      signatureOptionIndex: 1,
    });
    expect(session.handleFormulaAssistKey({ key: "Tab" })).toBe(true);
    expect(session.getState().editValue).toBe("=SUBTOTAL(2");
  });

  it("serves signature option help and applies a selected option", () => {
    session.startEditing("=SUBTOTAL(10,A1:A3)");
    session.setEditorSelection(12, 12);

    const help = session.getFormulaSignatureHelpResult();
    const optionState = session.getFormulaSignatureOptionState();

    expect(help).toMatchObject({
      functionId: "subtotal",
      activeParameterIndex: 0,
    });
    expect(optionState?.options.some((option) => option.value === "109")).toBe(true);
    expect(session.applyFormulaSignatureOption("109")).toBe(true);
    expect(session.getState()).toMatchObject({
      editValue: "=SUBTOTAL(109,A1:A3)",
      editorSelectionStart: 13,
      editorSelectionEnd: 13,
    });
  });

  it("extracts formula refs and text segments from the current edit buffer", () => {
    const sheetId = activeSheetId(session);
    session.setSelection({ row: 1, col: 1 }, { row: 2, col: 2 });
    expect(session.defineNamedRange("Sales")).toBe(true);

    session.setActiveCell({ row: 0, col: 0 });
    session.startEditing("=SUM(Sales)+A1");

    const refs = session.getFormulaRefs();

    expect(refs.map((ref) => ref.label)).toEqual(["Sales", "A1"]);
    expect(refs[0]).toMatchObject({
      cells: [
        { row: 1, col: 1 },
        { row: 1, col: 2 },
        { row: 2, col: 1 },
        { row: 2, col: 2 },
      ],
      sheet: engine.getState().sheets[sheetId].name,
    });

    expect(session.getFormulaRefTextSegments(refs)).toEqual([
      { text: "=" },
      { text: "SUM(" },
      { text: "Sales", color: refs[0]?.color },
      { text: ")+" },
      { text: "A1", color: refs[1]?.color },
    ]);
  });
});

describe("SpreadsheetSession navigation and semantic commands", () => {
  let engine: SpreadsheetEngine;
  let session: SpreadsheetSession;

  beforeEach(() => {
    ({ engine, session } = createHarness());
  });

  it("navigates the active cell without entering edit mode", () => {
    session.selection.navigate("right");
    session.selection.navigate("down");

    expect(session.getState().selection.activeCell).toEqual({ row: 1, col: 1 });
    expect(session.getState().editingCell).toBeNull();
  });

  it("extends the selection with shift navigation", () => {
    session.selection.navigate("right", true);
    session.selection.navigate("down", true);

    const s = session.getState();
    expect(s.selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(s.selection.ranges[0].start).toEqual({ row: 0, col: 0 });
    expect(s.selection.ranges[0].end).toEqual({ row: 1, col: 1 });
  });

  it("adds a disjoint range and keeps extending only the most recent range", () => {
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.selection.addRange({ row: 2, col: 2 });
    session.selection.extend({ row: 3, col: 3 });

    expect(session.getState().selection).toEqual({
      activeCell: { row: 2, col: 2 },
      ranges: [
        {
          start: { row: 0, col: 0 },
          end: { row: 0, col: 1 },
        },
        {
          start: { row: 2, col: 2 },
          end: { row: 3, col: 3 },
        },
      ],
    });
  });

  it("selects all cells, columns, and rows from grid headers", () => {
    expect(session.selection.selectAllHeaders(20, 10)).toBe(true);
    expect(session.getState().selection).toEqual({
      activeCell: { row: 0, col: 0 },
      ranges: [{
        start: { row: 0, col: 0 },
        end: { row: 19, col: 9 },
      }],
    });

    expect(session.selection.selectColumnHeader(2, 20)).toBe(true);
    expect(session.getState().selection).toEqual({
      activeCell: { row: 0, col: 2 },
      ranges: [{
        start: { row: 0, col: 2 },
        end: { row: 19, col: 2 },
      }],
    });

    expect(session.selection.selectRowHeader(3, 10)).toBe(true);
    expect(session.getState().selection).toEqual({
      activeCell: { row: 3, col: 0 },
      ranges: [{
        start: { row: 3, col: 0 },
        end: { row: 3, col: 9 },
      }],
    });
  });

  it("supports additive and shift header selections", () => {
    session.selection.selectColumnHeader(1, 20);

    expect(session.selection.selectColumnHeader(3, 20, false, true)).toBe(true);
    expect(session.getState().selection).toEqual({
      activeCell: { row: 0, col: 3 },
      ranges: [
        {
          start: { row: 0, col: 1 },
          end: { row: 19, col: 1 },
        },
        {
          start: { row: 0, col: 3 },
          end: { row: 19, col: 3 },
        },
      ],
    });

    expect(session.selection.selectColumnHeader(4, 20, true, false)).toBe(true);
    expect(session.getState().selection).toEqual({
      activeCell: { row: 0, col: 3 },
      ranges: [{
        start: { row: 0, col: 3 },
        end: { row: 19, col: 4 },
      }],
    });
  });

  it("extends header selections during header drag", () => {
    session.selection.selectColumnHeader(1, 20);

    expect(session.selection.extendColumnHeaderSelection(3, 20)).toBe(true);
    expect(session.getState().selection).toEqual({
      activeCell: { row: 0, col: 1 },
      ranges: [{
        start: { row: 0, col: 1 },
        end: { row: 19, col: 3 },
      }],
    });

    session.selection.selectRowHeader(2, 10);
    expect(session.selection.extendRowHeaderSelection(4, 10)).toBe(true);
    expect(session.getState().selection).toEqual({
      activeCell: { row: 2, col: 0 },
      ranges: [{
        start: { row: 2, col: 0 },
        end: { row: 4, col: 9 },
      }],
    });
  });

  it("prepares header context menu selection without committing edits", () => {
    expect(session.selection.prepareColumnHeaderContextMenuSelection(2, 20)).toBe(true);
    expect(session.getState().selection).toEqual({
      activeCell: { row: 0, col: 2 },
      ranges: [{
        start: { row: 0, col: 2 },
        end: { row: 19, col: 2 },
      }],
    });

    session.startEditing("draft");
    expect(session.selection.prepareRowHeaderContextMenuSelection(3, 10)).toBe(false);
    expect(session.getState().editingCell).toEqual({ row: 0, col: 2 });
    expect(session.getState().editValue).toBe("draft");
  });

  it("prepares body context menu selection from renderer targets", () => {
    expect(session.selection.prepareBodyContextMenuSelection(
      { row: 2, col: 3 },
      false,
    )).toBe(true);
    expect(session.getState().selection).toEqual({
      activeCell: { row: 2, col: 3 },
      ranges: [{
        start: { row: 2, col: 3 },
        end: { row: 2, col: 3 },
      }],
    });

    expect(session.selection.prepareBodyContextMenuSelection(
      { row: 4, col: 5 },
      true,
    )).toBe(true);
    expect(session.getState().selection).toEqual({
      activeCell: { row: 2, col: 3 },
      ranges: [{
        start: { row: 2, col: 3 },
        end: { row: 2, col: 3 },
      }],
    });

    session.startEditing("draft");
    expect(session.selection.prepareBodyContextMenuSelection(
      { row: 4, col: 5 },
      false,
    )).toBe(false);
    expect(session.getState().editingCell).toEqual({ row: 2, col: 3 });
    expect(session.getState().editValue).toBe("draft");
  });

  it("selects a renderer table range and commits a pending non-formula edit", () => {
    session.startEditing("42");

    expect(session.selection.selectTableRange({
      topLeft: { row: 1, col: 0 },
      bottomRight: { row: 3, col: 2 },
    })).toBe(true);

    expect(engine.getCellData(activeSheetId(session), 0, 0)?.input).toBe("42");
    expect(session.getState().editingCell).toBeNull();
    expect(session.getState().selection).toEqual({
      activeCell: { row: 1, col: 0 },
      ranges: [{
        start: { row: 1, col: 0 },
        end: { row: 3, col: 2 },
      }],
    });
  });

  it("adds renderer table ranges to the existing selection when additive", () => {
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });

    expect(session.selection.selectTableRange({
      topLeft: { row: 1, col: 0 },
      bottomRight: { row: 3, col: 2 },
    }, true)).toBe(true);

    expect(session.getState().selection).toEqual({
      activeCell: { row: 1, col: 0 },
      ranges: [
        {
          start: { row: 0, col: 0 },
          end: { row: 0, col: 0 },
        },
        {
          start: { row: 1, col: 0 },
          end: { row: 3, col: 2 },
        },
      ],
    });
  });

  it("does not select renderer table ranges while editing a formula", () => {
    session.startEditing("=SUM(");

    expect(session.selection.selectTableRange({
      topLeft: { row: 1, col: 0 },
      bottomRight: { row: 3, col: 2 },
    })).toBe(false);

    expect(session.getState().editingCell).toEqual({ row: 0, col: 0 });
    expect(session.getState().selection).toEqual({
      activeCell: { row: 0, col: 0 },
      ranges: [{
        start: { row: 0, col: 0 },
        end: { row: 0, col: 0 },
      }],
    });
  });

  it("defines and selects named ranges from the session selection", () => {
    const sheetId = activeSheetId(session);

    session.setSelection({ row: 1, col: 1 }, { row: 2, col: 2 });

    expect(session.defineNamedRange("Block")).toBe(true);
    expect(engine.getNamedRange("Block")).toEqual({
      name: "Block",
      sheetId,
      start: { row: 1, col: 1 },
      end: { row: 2, col: 2 },
    });

    session.setActiveCell({ row: 0, col: 0 });

    expect(session.selectNamedRange("Block")).toBe(true);
    expect(session.getState().selection).toEqual({
      activeCell: { row: 1, col: 1 },
      ranges: [{
        start: { row: 1, col: 1 },
        end: { row: 2, col: 2 },
      }],
    });
  });

  it("creates tables from the session selection through document history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Region");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "North");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "South");
    engine.setCellInput(sheetId, 2, 1, "20");

    session.setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });

    expect(session.getCreateTableRangeLabel()).toBe("=$A$1:$B$3");

    const table = session.createTableFromSelection({ name: "SalesData" });

    expect(table).toMatchObject({
      name: "SalesData",
      sheetId,
      hasHeaders: true,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
      columns: [
        { name: "Region", index: 0 },
        { name: "Amount", index: 1 },
      ],
    });
    expect(engine.getTable("salesdata")?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 2, col: 1 },
    });
    expect(session.getState().selection).toEqual({
      activeCell: { row: 0, col: 0 },
      ranges: [{
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      }],
    });

    session.undo();
    expect(engine.getTable("SalesData")).toBeUndefined();
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("North");

    session.redo();
    expect(engine.getTable("SalesData")?.columns.map((column) => column.name)).toEqual([
      "Region",
      "Amount",
    ]);
  });

  it("expands single-cell table creation to the active current region", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "3");
    engine.setCellInput(sheetId, 0, 3, "Separate");
    session.setActiveCell({ row: 1, col: 1 });

    expect(session.getCreateTableRangeLabel()).toBe("=$A$1:$B$2");

    const table = session.createTableFromSelection();

    expect(table).toMatchObject({
      name: "Table1",
      range: {
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
      },
    });
    expect(table?.columns.map((column) => column.name)).toEqual(["Product", "Qty"]);
    expect(session.getState().selection).toEqual({
      activeCell: { row: 0, col: 0 },
      ranges: [{
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
      }],
    });
  });

  it("creates tables from typed references", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "3");

    const result = session.createTableFromReference("=$A$1:$B$2", { hasHeaders: false });

    expect(result).toMatchObject({
      ok: true,
      table: {
        range: {
          start: { row: 0, col: 0 },
          end: { row: 1, col: 1 },
        },
        hasHeaders: false,
        columns: [
          { name: "Column1", index: 0 },
          { name: "Column2", index: 1 },
        ],
      },
    });
    expect(session.getState().selection).toMatchObject({
      activeCell: { row: 0, col: 0 },
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }],
    });
  });

  it("does not add table history for invalid session table commands", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Name");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "North");
    engine.setCellInput(sheetId, 1, 1, "10");

    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    expect(session.createTableFromSelection({ name: "SalesData" })).not.toBeNull();
    const undoDepth = session.getState().undoStack.length;

    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    session.addSelectionRange({ row: 2, col: 2 });
    expect(session.createTableFromSelection({ name: "OtherData" })).toBeNull();
    expect(session.getState().undoStack).toHaveLength(undoDepth);

    session.setSelection({ row: 1, col: 0 }, { row: 2, col: 1 });
    expect(session.createTableFromSelection({ name: "Overlap" })).toBeNull();
    expect(session.getState().undoStack).toHaveLength(undoDepth);

    session.undo();
    expect(Object.values(engine.getTables()).map((table) => table.name)).toEqual([]);
  });

  it("resizes tables through document history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 0, 2, "Region");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 1, 2, "West");

    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    const table = session.createTableFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();

    const resized = session.resizeTable(table!.id, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 2 },
    });
    expect(resized?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 2 },
    });
    expect(engine.getTable(table!.id)?.columns.map((column) => column.name)).toEqual([
      "Product",
      "Amount",
      "Region",
    ]);
    expect(session.getState().selection).toEqual({
      activeCell: { row: 0, col: 0 },
      ranges: [{
        start: { row: 0, col: 0 },
        end: { row: 1, col: 2 },
      }],
    });

    session.undo();
    expect(engine.getTable(table!.id)?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });

    session.redo();
    expect(engine.getTable(table!.id)?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 2 },
    });
  });

  it("renames and removes tables through document history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Open");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "Closed");
    engine.setCellInput(sheetId, 2, 1, "20");

    session.setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
    const table = session.createTableFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();
    const undoDepth = session.getState().undoStack.length;

    expect(session.renameTable(table!.id, "A1")).toBe(false);
    expect(session.getState().undoStack).toHaveLength(undoDepth);

    expect(session.renameTable(table!.id, "Q1Sales")).toBe(true);
    expect(engine.getTable("Q1Sales")?.id).toBe(table!.id);

    session.undo();
    expect(engine.getTable("SalesData")?.id).toBe(table!.id);
    expect(engine.getTable("Q1Sales")).toBeUndefined();

    session.redo();
    expect(engine.getTable("Q1Sales")?.id).toBe(table!.id);

    expect(engine.setFilterTargetColumnCriterion(
      { kind: "table", sheetId, tableId: table!.id },
      0,
      { type: "equals", value: "Open" },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({ 2: true });

    expect(session.removeTable(table!.id)).toBe(true);
    expect(engine.getTable(table!.id)).toBeUndefined();
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({});

    session.undo();
    expect(engine.getTable("Q1Sales")?.filter?.criteria[0]).toEqual({
      type: "equals",
      value: "Open",
    });
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({ 2: true });

    session.redo();
    expect(engine.getTable(table!.id)).toBeUndefined();
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({});
  });

  it("updates table totals through document history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Open");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "Closed");
    engine.setCellInput(sheetId, 2, 1, "20");

    session.setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
    const table = session.createTableFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();

    expect(session.setTableTotalRow(table!.id, true)).toMatchObject({
      showTotals: true,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      },
    });
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Total");

    const commandModel = session.getTableTotalRowCommandModel(table!.id, 1);
    expect(commandModel.createSetTotalCommand("sum")).toEqual({
      kind: "setTableColumnTotal",
      tableId: table!.id,
      columnIndex: 1,
      totalFunction: "sum",
    });

    expect(commandModel.dispatchCommand(
      commandModel.createSetTotalCommand("sum"),
    )).toBe(true);
    expect(engine.getTable(table!.id)?.columns[1].total)
      .toEqual({ function: "sum" });
    expect(engine.getCellData(sheetId, 3, 1)?.input).toBe("=SUBTOTAL(109,[Amount])");
    expect(cellValue(engine, session, 3, 1)).toBe(30);

    session.undo();
    expect(engine.getTable(table!.id)?.columns[1].total).toBeUndefined();
    expect(engine.getCellData(sheetId, 3, 1)).toBeUndefined();

    session.redo();
    expect(engine.getCellData(sheetId, 3, 1)?.input).toBe("=SUBTOTAL(109,[Amount])");

    session.undo();
    session.undo();
    expect(engine.getTable(table!.id)?.showTotals).toBeUndefined();
    expect(engine.getCellData(sheetId, 3, 0)).toBeUndefined();

    session.redo();
    expect(engine.getTable(table!.id)?.showTotals).toBe(true);
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Total");
  });

  it("updates table style options through document history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "10");

    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    const table = session.createTableFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();

    expect(session.setTableStyleOptions(table!.id, {
      showFilterButtons: false,
      bandedRows: false,
      firstColumn: true,
    })).toMatchObject({
      style: {
        showFilterButtons: false,
        bandedRows: false,
        firstColumn: true,
      },
    });
    expect(engine.getTable(table!.id)?.style?.firstColumn).toBe(true);

    session.undo();
    expect(engine.getTable(table!.id)?.style).toMatchObject({
      showFilterButtons: true,
      bandedRows: true,
      firstColumn: false,
    });

    session.redo();
    expect(engine.getTable(table!.id)?.style).toMatchObject({
      showFilterButtons: false,
      bandedRows: false,
      firstColumn: true,
    });
  });

  it("clears table filters when hiding the header row through document history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "20");

    session.setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
    const table = session.createTableFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();

    const target = { kind: "table" as const, sheetId, tableId: table!.id };
    expect(session.setFilterTargetColumnCriterion(target, 0, { type: "equals", value: "Tea" })).toBe(true);
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({ 2: true });

    expect(session.setTableStyleOptions(table!.id, {
      showHeaderRow: false,
      showFilterButtons: true,
    })?.style).toMatchObject({
      showHeaderRow: false,
      showFilterButtons: false,
    });
    expect(engine.getTable(table!.id)?.filter).toBeUndefined();
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({});

    session.undo();
    expect(engine.getTable(table!.id)?.style).toMatchObject({
      showHeaderRow: true,
      showFilterButtons: true,
    });
    expect(engine.getTable(table!.id)?.filter?.criteria[0]).toEqual({ type: "equals", value: "Tea" });
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({ 2: true });

    session.redo();
    expect(engine.getTable(table!.id)?.style).toMatchObject({
      showHeaderRow: false,
      showFilterButtons: false,
    });
    expect(engine.getTable(table!.id)?.filter).toBeUndefined();
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({});
    expect(session.setFilterTargetColumnCriterion(target, 0, { type: "equals", value: "Tea" })).toBe(false);
    expect(session.sortFilterTargetByColumn(target, 0, "asc")).toBe(false);
    expect(engine.getTable(table!.id)?.filter).toBeUndefined();
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({});
  });

  it("edits table body rows through session history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Open");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "Closed");
    engine.setCellInput(sheetId, 2, 1, "20");

    session.setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
    const table = session.createTableFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();
    expect(session.setTableTotalRow(table!.id, true)).not.toBeNull();
    expect(session.setTableColumnTotal(table!.id, 1, "sum")).not.toBeNull();

    session.setActiveCell({ row: 1, col: 0 });
    expect(session.canEditActiveTableRows()).toBe(true);
    expect(session.insertTableRowsBelow()).toBe(true);

    expect(engine.getTable(table!.id)?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 4, col: 1 },
    });
    expect(engine.getCellData(sheetId, 2, 0)).toBeUndefined();
    expect(engine.getCellData(sheetId, 4, 1)?.input).toBe("=SUBTOTAL(109,[Amount])");
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 2, col: 0 },
      end: { row: 2, col: 1 },
    });

    expect(session.deleteTableRows()).toBe(true);
    expect(engine.getTable(table!.id)?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 3, col: 1 },
    });
    expect(engine.getCellData(sheetId, 3, 1)?.input).toBe("=SUBTOTAL(109,[Amount])");

    session.undo();
    expect(engine.getTable(table!.id)?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 4, col: 1 },
    });
    expect(engine.getCellData(sheetId, 4, 1)?.input).toBe("=SUBTOTAL(109,[Amount])");

    session.undo();
    expect(engine.getTable(table!.id)?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 3, col: 1 },
    });
    expect(engine.getCellData(sheetId, 3, 1)?.input).toBe("=SUBTOTAL(109,[Amount])");
  });

  it("tabs through table data cells and appends a row at the end", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 0, 2, "Price");
    engine.setCellInput(sheetId, 0, 3, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 1, 2, "5");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "3");
    engine.setCellInput(sheetId, 2, 2, "7");

    session.setSelection({ row: 0, col: 0 }, { row: 2, col: 3 });
    const table = session.createTableFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();

    session.setActiveCell({ row: 1, col: 3 });
    session.startEditing("=[@Qty]*[@Price]");
    session.commitEdit();
    expect(session.setTableTotalRow(table!.id, true)).not.toBeNull();
    expect(session.setTableColumnTotal(table!.id, 3, "sum")).not.toBeNull();

    session.setActiveCell({ row: 1, col: 0 });
    session.tab();
    expect(session.getState().selection.activeCell).toEqual({ row: 1, col: 1 });

    session.setActiveCell({ row: 1, col: 3 });
    session.tab();
    expect(session.getState().selection.activeCell).toEqual({ row: 2, col: 0 });

    session.tab(true);
    expect(session.getState().selection.activeCell).toEqual({ row: 1, col: 3 });

    session.setActiveCell({ row: 2, col: 3 });
    session.tab();

    expect(engine.getTable(table!.id)?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 4, col: 3 },
    });
    expect(session.getState().selection).toEqual({
      activeCell: { row: 3, col: 0 },
      ranges: [{
        start: { row: 3, col: 0 },
        end: { row: 3, col: 0 },
      }],
    });
    expect(engine.getCellData(sheetId, 3, 3)?.input).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 4, 0)?.input).toBe("Total");
    expect(engine.getCellData(sheetId, 4, 3)?.input).toBe("=SUBTOTAL(109,[Amount])");
  });

  it("commits an edit with Tab and appends a table row from the last data cell", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "2");

    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    const table = session.createTableFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();

    session.setActiveCell({ row: 1, col: 1 });
    session.startEditing("3");
    session.commitEditAndMove(0, 1);

    expect(engine.getCellData(sheetId, 1, 1)?.input).toBe("3");
    expect(engine.getTable(table!.id)?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 2, col: 1 },
    });
    expect(session.getState().selection.activeCell).toEqual({ row: 2, col: 0 });
  });

  it("edits table columns through session history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 0, 2, "Price");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 1, 2, "5");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "3");
    engine.setCellInput(sheetId, 2, 2, "7");

    session.setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    const table = session.createTableFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();
    expect(session.setTableTotalRow(table!.id, true)).not.toBeNull();
    expect(session.setTableColumnTotal(table!.id, 2, "sum")).not.toBeNull();

    session.setSelection({ row: 0, col: 1 }, { row: 3, col: 1 });
    expect(session.canEditActiveTableColumns()).toBe(true);
    expect(session.insertTableColumnsLeft()).toBe(true);

    expect(engine.getTable(table!.id)?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 3, col: 3 },
    });
    expect(engine.getTable(table!.id)?.columns.map((column) => column.name)).toEqual([
      "Product",
      "Column2",
      "Qty",
      "Price",
    ]);
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("Column2");
    expect(engine.getCellData(sheetId, 3, 3)?.input).toBe("=SUBTOTAL(109,[Price])");
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 1 },
      end: { row: 3, col: 1 },
    });

    expect(session.deleteTableColumns()).toBe(true);
    expect(engine.getTable(table!.id)?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 3, col: 2 },
    });
    expect(engine.getTable(table!.id)?.columns.map((column) => column.name)).toEqual([
      "Product",
      "Qty",
      "Price",
    ]);
    expect(engine.getCellData(sheetId, 3, 2)?.input).toBe("=SUBTOTAL(109,[Price])");

    session.undo();
    expect(engine.getTable(table!.id)?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 3, col: 3 },
    });
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("Column2");

    session.undo();
    expect(engine.getTable(table!.id)?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 3, col: 2 },
    });
    expect(engine.getTable(table!.id)?.columns.map((column) => column.name)).toEqual([
      "Product",
      "Qty",
      "Price",
    ]);
  });

  it("uses visible table bounds for column edits when the header row is hidden", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "3");

    session.setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
    const table = session.createTableFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();
    expect(session.setTableStyleOptions(table!.id, { showHeaderRow: false })).not.toBeNull();

    session.setActiveCell({ row: 0, col: 1 });
    expect(session.canEditActiveTableColumns()).toBe(false);
    expect(session.insertTableColumnsLeft()).toBe(false);

    session.setActiveCell({ row: 1, col: 1 });
    expect(session.canEditActiveTableColumns()).toBe(true);
    expect(session.insertTableColumnsLeft()).toBe(true);

    expect(engine.getTable(table!.id)?.columns.map((column) => column.name)).toEqual([
      "Product",
      "Column2",
      "Qty",
    ]);
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 1, col: 1 },
      end: { row: 2, col: 1 },
    });
  });

  it("removes table duplicates through session history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "3");
    engine.setCellInput(sheetId, 3, 0, "Tea");
    engine.setCellInput(sheetId, 3, 1, "2");

    session.setSelection({ row: 0, col: 0 }, { row: 3, col: 1 });
    const table = session.createTableFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();

    const result = session.removeTableDuplicates(table!.id, [0, 1]);
    expect(result).toMatchObject({
      removedRowCount: 1,
      uniqueRowCount: 2,
    });
    expect(engine.getTable(table!.id)?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 2, col: 1 },
    });
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Coffee");
    expect(engine.getCellData(sheetId, 3, 0)).toBeUndefined();
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 2, col: 1 },
    });

    session.undo();
    expect(engine.getTable(table!.id)?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 3, col: 1 },
    });
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Tea");
  });

  it("sorts table rows through session history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Region");
    engine.setCellInput(sheetId, 0, 1, "Product");
    engine.setCellInput(sheetId, 0, 2, "Qty");
    engine.setCellInput(sheetId, 1, 0, "West");
    engine.setCellInput(sheetId, 1, 1, "Tea");
    engine.setCellInput(sheetId, 1, 2, "1");
    engine.setCellInput(sheetId, 2, 0, "East");
    engine.setCellInput(sheetId, 2, 1, "Pear");
    engine.setCellInput(sheetId, 2, 2, "2");
    engine.setCellInput(sheetId, 3, 0, "East");
    engine.setCellInput(sheetId, 3, 1, "Banana");
    engine.setCellInput(sheetId, 3, 2, "5");

    session.setSelection({ row: 0, col: 0 }, { row: 3, col: 2 });
    const table = session.createTableFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();

    const result = session.sortTableByColumns(table!.id, [
      { columnIndex: 0, order: "asc" },
      { columnIndex: 2, order: "desc" },
    ]);
    expect(result).toMatchObject({
      rowOrderChanged: true,
      sortStateChanged: true,
    });
    expect(engine.getCellData(sheetId, 1, 1)?.input).toBe("Banana");
    expect(engine.getCellData(sheetId, 2, 1)?.input).toBe("Pear");
    expect(engine.getCellData(sheetId, 3, 1)?.input).toBe("Tea");
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 3, col: 2 },
    });

    session.undo();
    expect(engine.getCellData(sheetId, 1, 1)?.input).toBe("Tea");
    expect(engine.getCellData(sheetId, 2, 1)?.input).toBe("Pear");
    expect(engine.getCellData(sheetId, 3, 1)?.input).toBe("Banana");
  });

  it("commits table calculated columns and overrides through session history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 0, 2, "Price");
    engine.setCellInput(sheetId, 0, 3, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 1, 2, "5");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "3");
    engine.setCellInput(sheetId, 2, 2, "7");

    session.setSelection({ row: 0, col: 0 }, { row: 2, col: 3 });
    const table = session.createTableFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();

    session.setActiveCell({ row: 1, col: 3 });
    session.startEditing("=[@Qty]*[@Price]");
    session.commitEdit();

    expect(engine.getTable(table!.id)?.columns[3]?.calculatedFormula).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 1, 3)?.input).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 2, 3)?.input).toBe("=[@Qty]*[@Price]");
    expect(cellValue(engine, session, 1, 3)).toBe(10);
    expect(cellValue(engine, session, 2, 3)).toBe(21);

    session.undo();
    expect(engine.getTable(table!.id)?.columns[3]?.calculatedFormula).toBeUndefined();
    expect(engine.getCellData(sheetId, 1, 3)).toBeUndefined();
    expect(engine.getCellData(sheetId, 2, 3)).toBeUndefined();

    session.redo();
    expect(engine.getTable(table!.id)?.columns[3]?.calculatedFormula).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 1, 3)?.input).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 2, 3)?.input).toBe("=[@Qty]*[@Price]");

    session.setSelection({ row: 2, col: 3 }, { row: 2, col: 3 });
    session.clearSelection();
    expect(engine.getTable(table!.id)?.columns[3]?.calculatedFormulaOverrides).toEqual({
      2: true,
    });
    expect(engine.getCellData(sheetId, 2, 3)?.input).toBe("");

    session.undo();
    expect(engine.getTable(table!.id)?.columns[3]?.calculatedFormulaOverrides).toBeUndefined();
    expect(engine.getCellData(sheetId, 2, 3)?.input).toBe("=[@Qty]*[@Price]");

    session.redo();
    expect(engine.getTable(table!.id)?.columns[3]?.calculatedFormulaOverrides).toEqual({
      2: true,
    });

    session.setActiveCell({ row: 1, col: 0 });
    expect(session.insertTableRowsBelow()).toBe(true);
    engine.setCellInput(sheetId, 2, 1, "4");
    engine.setCellInput(sheetId, 2, 2, "6");

    expect(engine.getCellData(sheetId, 2, 3)?.input).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 3, 3)?.input).toBe("");
    expect(engine.getTable(table!.id)?.columns[3]?.calculatedFormulaOverrides).toEqual({
      3: true,
    });
    expect(cellValue(engine, session, 2, 3)).toBe(24);
  });

  it("goes to references and named ranges through the session command", () => {
    const sheetId = activeSheetId(session);
    const otherSheetId = engine.addSheet();
    expect(engine.renameSheet(otherSheetId, "Sales Q1")).toBe(true);

    expect(session.goTo.goTo("'Sales Q1'!B4")).toMatchObject({
      ok: true,
      target: {
        sheetId: otherSheetId,
        label: "'Sales Q1'!B4",
      },
    });
    expect(session.getState().activeSheetId).toBe(otherSheetId);
    expect(session.getState().selection).toEqual({
      activeCell: { row: 3, col: 1 },
      ranges: [{
        start: { row: 3, col: 1 },
        end: { row: 3, col: 1 },
      }],
    });
    expect(session.getRecentGoToTargets()).toEqual(["'Sales Q1'!B4"]);

    session.setActiveSheet(sheetId);
    session.setSelection({ row: 1, col: 1 }, { row: 2, col: 2 });
    expect(session.defineNamedRange("Block")).toBe(true);
    session.setActiveCell({ row: 0, col: 0 });

    expect(session.goTo.goTo("block")).toMatchObject({
      ok: true,
      target: {
        kind: "namedRange",
        label: "Block",
      },
    });
    expect(session.getState().activeSheetId).toBe(sheetId);
    expect(session.getState().selection).toEqual({
      activeCell: { row: 1, col: 1 },
      ranges: [{
        start: { row: 1, col: 1 },
        end: { row: 2, col: 2 },
      }],
    });
    expect(session.getRecentGoToTargets()).toEqual(["Block", "'Sales Q1'!B4"]);
  });

  it("leaves the current selection untouched when Go To cannot resolve a target", () => {
    session.setSelection({ row: 1, col: 1 }, { row: 2, col: 2 });

    expect(session.goTo.goTo("A999")).toEqual({ ok: false, code: "invalidReference" });
    expect(session.getState().selection).toEqual({
      activeCell: { row: 1, col: 1 },
      ranges: [{
        start: { row: 1, col: 1 },
        end: { row: 2, col: 2 },
      }],
    });
    expect(session.getRecentGoToTargets()).toEqual([]);
  });

  it("selects the next Find match from the active cell without updating Go To recents", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "needle");
    engine.setCellInput(sheetId, 0, 2, "needle");
    engine.setCellInput(sheetId, 2, 0, "needle");
    session.setActiveCell({ row: 0, col: 0 });

    expect(session.findNext({ query: "needle" })).toMatchObject({
      ok: true,
      match: { sheetId, address: "C1" },
    });
    expect(session.getState().selection).toEqual({
      activeCell: { row: 0, col: 2 },
      ranges: [{ start: { row: 0, col: 2 }, end: { row: 0, col: 2 } }],
    });

    session.setActiveCell({ row: 0, col: 0 });
    expect(session.findNext({ query: "needle", searchBy: "columns" })).toMatchObject({
      ok: true,
      match: { sheetId, address: "A3" },
    });
    expect(session.getState().selection.activeCell).toEqual({ row: 2, col: 0 });
    expect(session.getRecentGoToTargets()).toEqual([]);
  });

  it("selects Find All matches without updating Go To recents", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "needle");
    engine.setCellInput(sheetId, 0, 2, "needle");
    session.setActiveCell({ row: 0, col: 0 });

    const [match] = session.findAll({ query: "needle" });
    expect(match).toMatchObject({ sheetId, address: "A1" });
    expect(session.selectFindMatch(match!)).toBe(true);

    expect(session.getState().selection).toEqual({
      activeCell: { row: 0, col: 0 },
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
    });
    expect(session.getRecentGoToTargets()).toEqual([]);
  });

  it("replaces the next match in cell contents and records undo", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "=A1+1");
    session.setActiveCell({ row: 0, col: 1 });

    expect(session.replaceNext({ query: "A1", replacement: "B1" })).toMatchObject({
      ok: true,
      match: { sheetId, address: "C1" },
      replacementCount: 1,
    });
    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("=B1+1");
    expect(cellValue(engine, session, 0, 2)).toBe(3);
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 2 });
    expect(session.getRecentGoToTargets()).toEqual([]);

    session.undo();

    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("=A1+1");
    expect(cellValue(engine, session, 0, 2)).toBe(2);
  });

  it("replaces a selected Find match instead of skipping to the following match", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "old");
    engine.setCellInput(sheetId, 0, 1, "old");
    session.setActiveCell({ row: 0, col: 0 });

    const result = session.findNext({ query: "old" });
    expect(result).toMatchObject({
      ok: true,
      match: { sheetId, address: "B1" },
    });
    if (!result.ok) throw new Error("Expected Find Next to select B1");

    expect(session.replaceMatch(result.match, { query: "old", replacement: "new" })).toMatchObject({
      ok: true,
      match: { sheetId, address: "B1" },
      replacementCount: 1,
    });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("old");
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("new");
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 1 });

    session.undo();

    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("old");
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("old");
  });

  it("replaces all occurrences as one undoable edit", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "old old");
    engine.setCellInput(sheetId, 0, 1, "old");
    engine.setCellInput(sheetId, 0, 2, "keep");

    expect(session.replaceAll({ query: "old", replacement: "new" })).toEqual({
      ok: true,
      replacementCount: 3,
    });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("new new");
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("new");
    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("keep");

    session.undo();

    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("old old");
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("old");
    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("keep");
  });

  it("replaces workbook matches across sheets as one undoable edit", () => {
    const firstSheetId = activeSheetId(session);
    const secondSheetId = engine.addSheet();

    engine.setCellInput(firstSheetId, 0, 0, "old");
    engine.setCellInput(firstSheetId, 0, 1, "old");
    engine.setCellInput(secondSheetId, 0, 0, "old");
    session.setActiveSheet(firstSheetId);

    expect(session.replaceAll({ query: "old", replacement: "new", within: "workbook" })).toEqual({
      ok: true,
      replacementCount: 3,
    });
    expect(engine.getCellData(firstSheetId, 0, 0)?.input).toBe("new");
    expect(engine.getCellData(firstSheetId, 0, 1)?.input).toBe("new");
    expect(engine.getCellData(secondSheetId, 0, 0)?.input).toBe("new");

    session.undo();

    expect(engine.getCellData(firstSheetId, 0, 0)?.input).toBe("old");
    expect(engine.getCellData(firstSheetId, 0, 1)?.input).toBe("old");
    expect(engine.getCellData(secondSheetId, 0, 0)?.input).toBe("old");
  });

  it("honors match case and whole-cell options when replacing", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "old");
    engine.setCellInput(sheetId, 0, 1, "Old");
    engine.setCellInput(sheetId, 0, 2, "older");

    expect(session.replaceAll({
      query: "old",
      replacement: "new",
      matchCase: true,
      matchEntireCell: true,
    })).toEqual({
      ok: true,
      replacementCount: 1,
    });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("new");
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("Old");
    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("older");

    session.undo();

    expect(session.replaceAll({
      query: "old",
      replacement: "new",
      matchCase: false,
      matchEntireCell: true,
    })).toEqual({
      ok: true,
      replacementCount: 2,
    });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("new");
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("new");
    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("older");
  });

  it("replaces wildcard whole-cell matches without double-counting empty wildcard matches", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "abc");

    expect(session.replaceAll({ query: "*", replacement: "x" })).toEqual({
      ok: true,
      replacementCount: 1,
    });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("x");
  });

  it("replaces against formulas rather than displayed formula values", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "2");
    engine.setCellInput(sheetId, 0, 1, "3");
    engine.setCellInput(sheetId, 0, 2, "=SUM(A1:B1)");

    expect(cellValue(engine, session, 0, 2)).toBe(5);
    expect(session.replaceAll({ query: "5", replacement: "6" })).toEqual({
      ok: false,
      code: "noMatch",
    });
    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("=SUM(A1:B1)");
    expect(cellValue(engine, session, 0, 2)).toBe(5);
  });

  it("finds displayed formula values only when looking in values", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "2");
    engine.setCellInput(sheetId, 0, 1, "3");
    engine.setCellInput(sheetId, 0, 2, "=SUM(A1:B1)");

    expect(session.findAll({ query: "SUM" })).toMatchObject([
      { sheetId, address: "C1", text: "=SUM(A1:B1)" },
    ]);
    expect(session.findAll({ query: "5", lookIn: "values" })).toMatchObject([
      { sheetId, address: "C1", text: "5" },
    ]);
    expect(session.findAll({ query: "SUM", lookIn: "values" })).toEqual([]);
  });

  it("finds across the workbook and leaves selection untouched when there is no match", () => {
    const firstSheetId = activeSheetId(session);
    const secondSheetId = engine.addSheet();
    engine.setCellInput(firstSheetId, 2, 0, "needle");
    engine.setCellInput(secondSheetId, 0, 1, "needle");

    session.setActiveSheet(firstSheetId);
    session.setActiveCell({ row: 2, col: 0 });

    expect(session.findNext({ query: "needle", within: "workbook" })).toMatchObject({
      ok: true,
      match: { sheetId: secondSheetId, address: "B1" },
    });
    expect(session.getState().activeSheetId).toBe(secondSheetId);
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 1 });

    expect(session.findNext({ query: "missing", within: "workbook" })).toEqual({
      ok: false,
      code: "noMatch",
    });
    expect(session.getState().activeSheetId).toBe(secondSheetId);
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 1 });
  });

  it("goes to special current region and last cell targets", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "Region");
    engine.setCellInput(sheetId, 0, 1, "Value");
    engine.setCellInput(sheetId, 1, 0, "North");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 6, 3, "Tail");

    session.setActiveCell({ row: 1, col: 1 });
    expect(session.goToSpecial("currentRegion")).toMatchObject({
      ok: true,
      target: {
        label: "A1:B2",
        range: {
          start: { row: 0, col: 0 },
          end: { row: 1, col: 1 },
        },
      },
    });
    expect(session.getState().selection).toEqual({
      activeCell: { row: 0, col: 0 },
      ranges: [{
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
      }],
    });

    expect(session.goToSpecial("lastCell")).toMatchObject({
      ok: true,
      target: {
        label: "D7",
        range: {
          start: { row: 6, col: 3 },
          end: { row: 6, col: 3 },
        },
      },
    });
    expect(session.getState().selection.activeCell).toEqual({ row: 6, col: 3 });
    expect(session.getRecentGoToTargets()).toEqual(["D7", "A1:B2"]);
  });

  it("falls back to the active cell for empty current regions", () => {
    session.setActiveCell({ row: 2, col: 2 });

    expect(session.goToSpecial("currentRegion")).toMatchObject({
      ok: true,
      target: {
        label: "C3",
        range: {
          start: { row: 2, col: 2 },
          end: { row: 2, col: 2 },
        },
      },
    });
    expect(session.goToSpecial("lastCell")).toEqual({ ok: false, code: "noUsedCell" });
    expect(session.getState().selection.activeCell).toEqual({ row: 2, col: 2 });
    expect(session.getRecentGoToTargets()).toEqual(["C3"]);
  });

  it("goes to special cell predicates within the selected range", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "=A1+5");
    engine.setCellInput(sheetId, 0, 2, "=UNKNOWN()");
    engine.setCellInput(sheetId, 1, 1, "text");
    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 2 });

    expect(session.goToSpecial("blanks")).toMatchObject({
      ok: true,
      target: {
        kind: "special",
        label: "Blanks",
        ranges: [
          { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } },
          { start: { row: 1, col: 2 }, end: { row: 1, col: 2 } },
        ],
      },
    });
    expect(session.getState().selection).toEqual({
      activeCell: { row: 1, col: 0 },
      ranges: [
        { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } },
        { start: { row: 1, col: 2 }, end: { row: 1, col: 2 } },
      ],
    });
    expect(session.getRecentGoToTargets()).toEqual([]);
  });

  it("uses the used range for special predicates when only one cell is selected", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "=A1+5");
    engine.setCellInput(sheetId, 4, 4, "Local");
    engine.setCellInput(sheetId, 4, 5, "Region");
    session.setActiveCell({ row: 4, col: 4 });

    expect(session.goToSpecial("formulas")).toMatchObject({
      ok: true,
      target: {
        kind: "special",
        label: "Formulas",
        ranges: [
          { start: { row: 0, col: 1 }, end: { row: 0, col: 1 } },
        ],
      },
    });
    expect(session.getState().selection).toEqual({
      activeCell: { row: 0, col: 1 },
      ranges: [
        { start: { row: 0, col: 1 }, end: { row: 0, col: 1 } },
      ],
    });
  });

  it("filters special constants and formulas by Excel value subtype", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "text");
    engine.setCellInput(sheetId, 0, 2, "=A1+5");
    engine.setCellInput(sheetId, 0, 3, "=UNKNOWN()");
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 3 });

    expect(session.goToSpecial("constants", { valueTypes: ["text"] })).toMatchObject({
      ok: true,
      target: {
        kind: "special",
        ranges: [
          { start: { row: 0, col: 1 }, end: { row: 0, col: 1 } },
        ],
      },
    });

    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 3 });
    expect(session.goToSpecial("formulas", { valueTypes: ["errors"] })).toMatchObject({
      ok: true,
      target: {
        kind: "special",
        ranges: [
          { start: { row: 0, col: 3 }, end: { row: 0, col: 3 } },
        ],
      },
    });
  });

  it("goes to special visible cells within the Excel search scope", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "Start");
    engine.setCellInput(sheetId, 3, 3, "End");
    expect(engine.hideRows(sheetId, 1)).toBe(true);
    expect(engine.hideColumns(sheetId, 2)).toBe(true);
    expect(engine.setFilteredRows(sheetId, [3])).toBe(true);
    session.setActiveCell({ row: 0, col: 0 });

    expect(session.goToSpecial("visibleCellsOnly")).toMatchObject({
      ok: true,
      target: {
        kind: "special",
        label: "Visible cells only",
        ranges: [
          { start: { row: 0, col: 0 }, end: { row: 0, col: 1 } },
          { start: { row: 0, col: 3 }, end: { row: 0, col: 3 } },
          { start: { row: 2, col: 0 }, end: { row: 2, col: 1 } },
          { start: { row: 2, col: 3 }, end: { row: 2, col: 3 } },
        ],
      },
    });
    expect(session.getState().selection).toEqual({
      activeCell: { row: 0, col: 0 },
      ranges: [
        { start: { row: 0, col: 0 }, end: { row: 0, col: 1 } },
        { start: { row: 0, col: 3 }, end: { row: 0, col: 3 } },
        { start: { row: 2, col: 0 }, end: { row: 2, col: 1 } },
        { start: { row: 2, col: 3 }, end: { row: 2, col: 3 } },
      ],
    });
  });

  it("leaves the current selection untouched when special predicates find no matches", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "10");
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });

    expect(session.goToSpecial("errors")).toEqual({ ok: false, code: "noMatchingCells" });
    expect(session.getState().selection).toEqual({
      activeCell: { row: 0, col: 0 },
      ranges: [
        { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
      ],
    });
  });

  it("serves formula bar selection labels, name-box labels, and display values", () => {
    const sheetId = activeSheetId(session);

    expect(session.selection.getLabel()).toBe("A1");
    expect(session.selection.getNameBoxLabel()).toBe("A1");

    session.selection.setRange({ row: 1, col: 1 }, { row: 2, col: 2 });

    expect(session.selection.getLabel()).toBe("B2:C3");
    expect(session.defineNamedRange("Block")).toBe(true);
    expect(session.selection.getModel()).toMatchObject({
      activeCell: { row: 1, col: 1 },
      activeCellLabel: "B2",
      bounds: {
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 2, col: 2 },
      },
      hasSingleRange: true,
      label: "B2:C3",
      nameBoxLabel: "Block",
    });

    engine.setCellInput(sheetId, 0, 0, "hello");
    session.selection.setActiveCell({ row: 0, col: 0 });
    expect(session.getFormulaBarDisplayValue()).toBe("hello");

    session.startEditing("draft");
    expect(session.getFormulaBarDisplayValue()).toBe("draft");
  });

  it("serves the formula bar argument separator from the spreadsheet dialect", () => {
    const localized = createHarness("fr-FR").session;

    expect(createHarness("en-US").session.getFormulaArgumentSeparator()).toBe(",");
    expect(localized.getFormulaArgumentSeparator()).toBe(";");
  });

  it("tabs between cells when not editing", () => {
    session.tab();
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 1 });

    session.tab(true);
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 0 });
  });

  it("skips hidden columns while navigating and keeps whole-row selections anchored to visible cells", () => {
    session.setSelection({ row: 0, col: 0 }, { row: 19, col: 1 });
    expect(session.hideColumns()).toBe(true);

    session.setActiveCell({ row: 0, col: 0 });
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 2 });
    session.navigate("right");
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 3 });

    session.setSelection({ row: 4, col: 0 }, { row: 4, col: 9 });
    expect(session.getState().selection.activeCell).toEqual({ row: 4, col: 2 });
  });

  it("hides selected rows, keeps a visible row selected, and can show adjacent hidden rows again", () => {
    const sheetId = activeSheetId(session);
    session.setSelection({ row: 2, col: 0 }, { row: 2, col: 9 });

    expect(session.hideRows()).toBe(true);
    expect(engine.getState().sheets[sheetId].hiddenRows?.[2]).toBe(true);
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 3, col: 0 },
      end: { row: 3, col: 9 },
    });

    expect(session.showHiddenRows()).toBe(true);
    expect(engine.getState().sheets[sheetId].hiddenRows?.[2]).toBeUndefined();
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 3, col: 0 },
      end: { row: 3, col: 9 },
    });
  });

  it("derives grid context menu sections from session state", () => {
    const sheetId = activeSheetId(session);

    session.setSelection({ row: 2, col: 0 }, { row: 2, col: 9 });
    const rowContextMenuModel = session.getGridContextMenuModel("row");
    expect(rowContextMenuModel.sections.map((section) => section.kind)).toEqual([
      "clipboard",
      "clear",
      "rowVisibility",
      "rowStructural",
    ]);
    expect(rowContextMenuModel.sections.find((section) => section.kind === "clipboard"))
      .toMatchObject({
        items: [
          { kind: "cut", command: { kind: "cut" }, enabled: true },
          { kind: "copy", command: { kind: "copy" }, enabled: true },
          { kind: "paste", command: { kind: "paste" }, enabled: true },
          {
            kind: "insertClipboardCells",
            command: { kind: "insertClipboardCells", shift: "down" },
            enabled: false,
          },
          {
            kind: "pasteSpecial",
            enabled: false,
            items: [
              { kind: "pasteSpecialMode", mode: "values", enabled: false },
              { kind: "pasteSpecialMode", mode: "formats", enabled: false },
              { kind: "pasteSpecialMode", mode: "formula", enabled: false },
            ],
          },
        ],
      });
    expect(rowContextMenuModel.sections.find((section) => section.kind === "rowVisibility"))
      .toMatchObject({
        items: [{ kind: "hideRows", enabled: true }],
      });
    expect(rowContextMenuModel.sections.find((section) => section.kind === "rowStructural"))
      .toMatchObject({
        items: [
          { kind: "insertRowsAbove", enabled: true },
          { kind: "insertRowsBelow", enabled: true },
          { kind: "deleteRows", enabled: true },
        ],
      });

    expect(engine.hideRows(sheetId, 1)).toBe(true);
    const rowContextMenuModelWithHiddenNeighbor = session.getGridContextMenuModel("row");
    expect(
      rowContextMenuModelWithHiddenNeighbor.sections.find(
        (section) => section.kind === "rowVisibility",
      ),
    ).toMatchObject({
      items: [
        { kind: "hideRows", enabled: true },
        { kind: "showHiddenRows", enabled: true },
      ],
    });

    session.setSelection({ row: 0, col: 2 }, { row: 19, col: 2 });
    const columnContextMenuModel = session.getGridContextMenuModel("column");
    expect(columnContextMenuModel.sections.map((section) => section.kind)).toEqual([
      "clipboard",
      "clear",
      "columnVisibility",
      "columnStructural",
    ]);
    expect(columnContextMenuModel.sections.find((section) => section.kind === "clipboard"))
      .toMatchObject({
        items: [
          { kind: "cut", command: { kind: "cut" }, enabled: true },
          { kind: "copy", command: { kind: "copy" }, enabled: true },
          { kind: "paste", command: { kind: "paste" }, enabled: true },
          {
            kind: "insertClipboardCells",
            command: { kind: "insertClipboardCells", shift: "right" },
            enabled: false,
          },
          {
            kind: "pasteSpecial",
            enabled: false,
            items: [
              { kind: "pasteSpecialMode", mode: "values", enabled: false },
              { kind: "pasteSpecialMode", mode: "formats", enabled: false },
              { kind: "pasteSpecialMode", mode: "formula", enabled: false },
              { kind: "pasteSpecialMode", mode: "column-width", enabled: false },
            ],
          },
        ],
      });
    expect(columnContextMenuModel.sections.find((section) => section.kind === "columnVisibility"))
      .toMatchObject({
        items: [{ kind: "hideColumns", enabled: true }],
      });
    expect(columnContextMenuModel.sections.find((section) => section.kind === "columnStructural"))
      .toMatchObject({
        items: [
          { kind: "insertColumnsLeft", enabled: true },
          { kind: "insertColumnsRight", enabled: true },
          { kind: "deleteColumns", enabled: true },
        ],
      });

    expect(engine.hideColumns(sheetId, 1)).toBe(true);
    const columnContextMenuModelWithHiddenNeighbor = session.getGridContextMenuModel("column");
    expect(
      columnContextMenuModelWithHiddenNeighbor.sections.find(
        (section) => section.kind === "columnVisibility",
      ),
    ).toMatchObject({
      items: [
        { kind: "hideColumns", enabled: true },
        { kind: "showHiddenColumns", enabled: true },
      ],
    });

    session.copy();
    const cellContextMenuModel = session.getGridContextMenuModel("cell");
    expect(cellContextMenuModel).toMatchObject({
      clipboardMode: "copy",
    });
    expect(cellContextMenuModel.sections.find((section) => section.kind === "clipboard"))
      .toMatchObject({
        items: [
          { kind: "cut", command: { kind: "cut" }, enabled: true },
          { kind: "copy", command: { kind: "copy" }, enabled: true },
          { kind: "paste", command: { kind: "paste" }, enabled: true },
          {
            kind: "insertClipboardCells",
            command: { kind: "insertClipboardCells", shift: "down" },
            enabled: true,
          },
          {
            kind: "pasteSpecial",
            enabled: true,
            items: [
              {
                kind: "pasteSpecialMode",
                mode: "values",
                command: { kind: "pasteSpecial", mode: "values" },
                enabled: true,
              },
              { kind: "pasteSpecialMode", mode: "formats", enabled: true },
              { kind: "pasteSpecialMode", mode: "formula", enabled: true },
              { kind: "pasteSpecialMode", mode: "column-width", enabled: true },
            ],
          },
        ],
      });
  });

  it("executes grid context menu commands through the session model", () => {
    const sheetId = activeSheetId(session);

    session.insertText("Alpha");
    session.commitEdit();

    expect(session.getGridContextMenuModel("cell").dispatchCommand({
      kind: "copy",
    })).toBe(true);
    expect(session.getState().clipboardMode).toBe("copy");
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    session.setActiveCell({ row: 0, col: 1 });
    expect(session.getGridContextMenuModel("cell").dispatchCommand({
      kind: "paste",
    })).toBe(true);
    expect(cellValue(engine, session, 0, 1)).toBe("Alpha");
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.getGridContextMenuModel("cell").dispatchCommand({
      kind: "clearContent",
    })).toBe(true);
    expect(cellValue(engine, session, 0, 1)).toBeNull();

    session.setSelection({ row: 2, col: 0 }, { row: 2, col: 9 });
    expect(session.getGridContextMenuModel("row").dispatchCommand({
      kind: "hideRows",
    })).toBe(true);
    expect(engine.getState().sheets[sheetId].hiddenRows?.[2]).toBe(true);
  });

  it("restores manual row visibility through undo and redo", () => {
    const sheetId = activeSheetId(session);
    session.setSelection({ row: 2, col: 0 }, { row: 2, col: 9 });

    expect(session.hideRows()).toBe(true);
    expect(engine.getState().sheets[sheetId].hiddenRows?.[2]).toBe(true);

    session.undo();
    expect(engine.getState().sheets[sheetId].hiddenRows?.[2]).toBeUndefined();

    session.redo();
    expect(engine.getState().sheets[sheetId].hiddenRows?.[2]).toBe(true);
  });

  it("keeps filter-hidden rows separate from manual hidden rows during navigation", () => {
    const sheetId = activeSheetId(session);

    expect(engine.setFilteredRows(sheetId, [2, 4])).toBe(true);
    expect(engine.getState().sheets[sheetId].hiddenRows?.[2]).toBeUndefined();
    expect(engine.getState().sheets[sheetId].filteredRows?.[2]).toBe(true);
    expect(engine.isRowHidden(sheetId, 2)).toBe(true);
    expect(engine.isRowManuallyHidden(sheetId, 2)).toBe(false);
    expect(engine.isRowFiltered(sheetId, 2)).toBe(true);

    session.setActiveCell({ row: 2, col: 0 });
    expect(session.getState().selection.activeCell).toEqual({ row: 3, col: 0 });

    session.setSelection({ row: 3, col: 0 }, { row: 3, col: 9 });
    expect(session.showHiddenRows()).toBe(false);
    expect(engine.isRowHidden(sheetId, 2)).toBe(true);

    expect(engine.clearFilteredRows(sheetId)).toBe(true);
    expect(engine.isRowHidden(sheetId, 2)).toBe(false);
  });

  it("applies a range filter while keeping the header row visible", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 1, 0, "Open");
    engine.setCellInput(sheetId, 2, 0, "Closed");
    engine.setCellInput(sheetId, 3, 0, "open");

    expect(session.filters.applyRangeFilter(
      normalizeBounds({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 0 },
      }),
      { 0: { type: "equals", value: "open" } },
    )).toBe(true);

    const sheet = engine.getState().sheets[sheetId];
    expect(sheet.filters?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 3, col: 0 },
    });
    expect(sheet.filteredRows).toEqual({ 2: true });
    expect(engine.isRowHidden(sheetId, 0)).toBe(false);
    expect(engine.isRowHidden(sheetId, 2)).toBe(true);

    session.undo();
    expect(engine.getState().sheets[sheetId].filters).toBeUndefined();
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({});

    session.redo();
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true });
  });

  it("creates and updates range filters from the current selection", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 1, 0, "Open");
    engine.setCellInput(sheetId, 2, 0, "Closed");
    engine.setCellInput(sheetId, 3, 0, "Open");

    session.setActiveCell({ row: 1, col: 0 });

    expect(session.filters.canCreateRangeFilter()).toBe(true);
    expect(session.filters.createRangeFilterFromSelection()).toBe(true);
    expect(engine.getState().sheets[sheetId].filters?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 3, col: 0 },
    });

    expect(session.filters.canFilterBySelectedCellValue()).toBe(true);
    expect(session.filters.filterBySelectedCellValue()).toBe(true);
    expect(engine.getState().sheets[sheetId].filters?.criteria[0]).toEqual({
      type: "equals",
      value: "Open",
    });
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true });

    expect(session.filters.setFilterColumnCriterion(
      0,
      { type: "equals", value: "Closed" },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 1: true, 3: true });

    expect(session.filters.clearFilterColumn(0)).toBe(true);
    expect(engine.getState().sheets[sheetId].filters?.criteria).toEqual({});
    expect(session.filters.canClearRangeFilters()).toBe(true);
  });

  it("serves worksheet filter header and menu read models", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Open");
    engine.setCellInput(sheetId, 1, 1, "30");
    engine.setCellInput(sheetId, 2, 0, "Closed");
    engine.setCellInput(sheetId, 2, 1, "10");
    engine.setCellInput(sheetId, 3, 0, "Open");
    engine.setCellInput(sheetId, 3, 1, "20");
    engine.formatCells(sheetId, [{ row: 1, col: 0 }], { bgColor: "#34A853" });

    expect(session.applyRangeFilter(
      normalizeBounds({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      }),
      { 0: { type: "equals", value: "Open" } },
    )).toBe(true);

    const resolveDisplayText = (cell: CellData | undefined) => cell?.input ?? "";
    expect(session.getFilterHeaderModel(0, 1, resolveDisplayText)).toEqual({
      target: { kind: "range", sheetId },
      bounds: {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 3, col: 1 },
      },
      columns: [
        { col: 0, headerLabel: "Status", filtered: true, sorted: false },
        { col: 1, headerLabel: "Amount", filtered: false, sorted: false },
      ],
    });
    expect(session.getFilterHeaderModel(0, 1)?.columns.map((column) => ({
      col: column.col,
      headerLabel: column.headerLabel,
    }))).toEqual([
      { col: 0, headerLabel: "Status" },
      { col: 1, headerLabel: "Amount" },
    ]);

    const statusModel = session.getFilterHeaderMenuModel(0, resolveDisplayText, "(Blanks)");
    expect(statusModel?.target).toEqual({ kind: "range", sheetId });
    expect(statusModel?.activeCriterion).toEqual({ type: "equals", value: "Open" });
    expect(statusModel?.columnValueType).toBe("text");
    expect(statusModel?.options.map((option) => ({
      label: option.label,
      count: option.count,
      criterion: option.criterion,
    }))).toEqual([
      { label: "Closed", count: 1, criterion: { type: "equals", value: "Closed" } },
      { label: "Open", count: 2, criterion: { type: "equals", value: "Open" } },
    ]);
    expect(statusModel?.filterColorOptions).toEqual([
      { key: "bgColor:#34a853", target: "bgColor", color: "#34a853" },
    ]);

    expect(session.getFilterHeaderMenuModel(1, resolveDisplayText, "(Blanks)")?.columnValueType)
      .toBe("number");
  });

  it("tracks the active filter header menu source for renderer derivation", () => {
    const sheetId = activeSheetId(session);
    const source = {
      target: { kind: "range" as const, sheetId },
      col: 1,
    };
    let notifications = 0;
    const unsubscribe = session.subscribe(() => {
      notifications += 1;
    });

    session.filters.setActiveHeaderMenuSource(source);

    expect(session.filters.getActiveHeaderMenuSource()).toEqual(source);
    expect(notifications).toBe(1);

    const returnedSource = session.filters.getActiveHeaderMenuSource();
    expect(returnedSource).not.toBeNull();
    returnedSource!.col = 9;
    returnedSource!.target = { kind: "range", sheetId: "mutated-sheet" };
    expect(session.filters.getActiveHeaderMenuSource()).toEqual(source);

    session.filters.setActiveHeaderMenuSource({
      target: { kind: "range", sheetId },
      col: 1,
    });
    expect(notifications).toBe(1);

    session.filters.clearActiveHeaderMenuSource();

    expect(session.filters.getActiveHeaderMenuSource()).toBeNull();
    expect(notifications).toBe(2);
    unsubscribe();
  });

  it("serves table filter header models and targets table criteria", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Open");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "Closed");
    engine.setCellInput(sheetId, 2, 1, "20");
    engine.setCellInput(sheetId, 3, 0, "Open");
    engine.setCellInput(sheetId, 3, 1, "30");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 1 },
    });
    expect(table).not.toBeNull();

    const resolveDisplayText = (cell: CellData | undefined) => cell?.input ?? "";
    const [model] = session.filters.getHeaderModels(0, 1, resolveDisplayText);
    expect(model).toMatchObject({
      target: { kind: "table", sheetId, tableId: table!.id },
      bounds: {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 3, col: 1 },
      },
      columns: [
        { col: 0, headerLabel: "Status", filtered: false, sorted: false },
        { col: 1, headerLabel: "Amount", filtered: false, sorted: false },
      ],
    });

    expect(session.filters.setFilterTargetColumnCriterion(
      model!.target,
      0,
      { type: "equals", value: "Open" },
    )).toBe(true);
    expect(engine.getTable(table!.id)?.filter?.criteria[0]).toEqual({
      type: "equals",
      value: "Open",
    });
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true });
    expect(session.filters.canClearRangeFilters()).toBe(false);

    const menuModel = session.filters.getTargetHeaderMenuModel(
      model!.target,
      0,
      resolveDisplayText,
      "(Blanks)",
    );
    expect(menuModel?.target).toEqual(model!.target);
    expect(menuModel?.activeCriterion).toEqual({ type: "equals", value: "Open" });
  });

  it("sorts table filter targets with undo and redo history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Pending");
    engine.setCellInput(sheetId, 1, 1, "30");
    engine.setCellInput(sheetId, 2, 0, "Open");
    engine.setCellInput(sheetId, 2, 1, "10");
    engine.setCellInput(sheetId, 3, 0, "Closed");
    engine.setCellInput(sheetId, 3, 1, "20");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 1 },
    });
    expect(table).not.toBeNull();
    const target = { kind: "table" as const, sheetId, tableId: table!.id };

    expect(session.sortFilterTargetByColumn(target, 0, "asc")).toBe(true);
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Closed");
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Open");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Pending");
    expect(engine.getTable(table!.id)?.filter?.sort).toEqual({
      kind: "value",
      col: 0,
      order: "asc",
    });

    const resolveDisplayText = (cell: CellData | undefined) => cell?.input ?? "";
    const headerModel = session.getFilterHeaderModels(0, 1, resolveDisplayText)[0];
    expect(headerModel?.columns[0]).toMatchObject({
      col: 0,
      sorted: true,
      sort: {
        kind: "value",
        col: 0,
        order: "asc",
      },
    });
    expect(session.getFilterTargetHeaderMenuModel(
      target,
      0,
      resolveDisplayText,
    )?.activeSort).toEqual({
      kind: "value",
      col: 0,
      order: "asc",
    });

    session.undo();
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Pending");
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Open");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Closed");
    expect(engine.getTable(table!.id)?.filter?.sort).toBeUndefined();

    session.redo();
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Closed");
    expect(engine.getTable(table!.id)?.filter?.sort).toEqual({
      kind: "value",
      col: 0,
      order: "asc",
    });
  });

  it("builds worksheet filter menu drafts and criteria through session", () => {
    ({ engine, session } = createHarness("fr-FR", "dmy", ",", "."));
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Amount");
    engine.setCellInput(sheetId, 1, 0, "1,5");
    engine.setCellInput(sheetId, 2, 0, "3");
    engine.setCellInput(sheetId, 3, 0, "12,5");

    expect(session.applyRangeFilter(
      normalizeBounds({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 0 },
      }),
      {},
    )).toBe(true);

    const resolveDisplayText = (cell: CellData | undefined) => cell?.input ?? "";
    const model = session.filters.getHeaderMenuModel(0, resolveDisplayText);
    expect(model?.col).toBe(0);
    expect(model?.columnValueType).toBe("number");
    expect(model!.commands.sortAscending).toEqual({
      kind: "sortByColumn",
      filterTarget: model!.target,
      col: 0,
      order: "asc",
    });
    expect(model!.draft.conditionOperators).toEqual([
      { operator: "equals", needsValue: true },
      { operator: "notEquals", needsValue: true },
      { operator: "greaterThan", needsValue: true },
      { operator: "greaterThanOrEqual", needsValue: true },
      { operator: "lessThan", needsValue: true },
      { operator: "lessThanOrEqual", needsValue: true },
      { operator: "blank", needsValue: false },
      { operator: "nonBlank", needsValue: false },
    ]);
    expect(model!.draft.defaultConditionValueOperator).toBe("equals");

    const initialDraft = model!.draft.initialDraftState;
    expect(initialDraft.mode).toBe("values");
    expect(initialDraft.selectedKeys).toEqual(model!.draft.defaultSelectedKeys);

    const criterion = model!.draft.buildCriterion(
      {
        ...initialDraft,
        mode: "conditions",
        firstCondition: { operator: "greaterThan", value: "2,5" },
        secondCondition: { operator: "chooseOne", value: "" },
      },
    );
    expect(criterion).toEqual({ type: "greaterThan", value: 2.5 });
    expect(model!.commands.createApplyCriterionCommand(criterion!)).toEqual({
      kind: "setFilterCriterion",
      filterTarget: model!.target,
      col: 0,
      criterion,
    });
    expect(model!.draft.areCriteriaEqual(criterion, { type: "greaterThan", value: 2.5 })).toBe(true);
    expect(session.filters.dispatchHeaderMenuCommand(
      model!.commands.createApplyCriterionCommand(criterion!),
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filters?.criteria[0]).toEqual({
      type: "greaterThan",
      value: 2.5,
    });
    expect(session.filters.dispatchHeaderMenuCommand(model!.commands.clearFilter)).toBe(true);
    expect(engine.getState().sheets[sheetId].filters?.criteria).toEqual({});
    expect(session.filters.dispatchHeaderMenuCommand({ kind: "unknown" })).toBe(false);
  });

  it("applies multi-select value-list filters through the engine model", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 1, 0, "Open");
    engine.setCellInput(sheetId, 2, 0, "Closed");
    engine.setCellInput(sheetId, 3, 0, "Pending");
    engine.setCellInput(sheetId, 4, 0, "");

    expect(session.applyRangeFilter(
      normalizeBounds({
        start: { row: 0, col: 0 },
        end: { row: 4, col: 0 },
      }),
      { 0: { type: "oneOf", values: ["Open", "Closed"], includeBlank: true } },
    )).toBe(true);

    const sheet = engine.getState().sheets[sheetId];
    expect(sheet.filters?.criteria[0]).toEqual({
      type: "oneOf",
      values: ["Closed", "Open"],
      includeBlank: true,
    });
    expect(sheet.filteredRows).toEqual({ 3: true });

    session.undo();
    expect(engine.getState().sheets[sheetId].filters).toBeUndefined();
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({});

    session.redo();
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 3: true });
  });

  it("applies compound text filters through session history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 1, 0, "P1");
    engine.setCellInput(sheetId, 2, 0, "P2");
    engine.setCellInput(sheetId, 3, 0, "Q1");
    engine.setCellInput(sheetId, 4, 0, "R3");

    expect(session.applyRangeFilter(
      normalizeBounds({
        start: { row: 0, col: 0 },
        end: { row: 4, col: 0 },
      }),
      {
        0: {
          type: "compound",
          operator: "or",
          criteria: [
            { type: "beginsWith", value: "p" },
            { type: "endsWith", value: "1" },
          ],
        },
      },
    )).toBe(true);

    const sheet = engine.getState().sheets[sheetId];
    expect(sheet.filters?.criteria[0]).toEqual({
      type: "compound",
      operator: "or",
      criteria: [
        { type: "beginsWith", value: "p" },
        { type: "endsWith", value: "1" },
      ],
    });
    expect(sheet.filteredRows).toEqual({ 4: true });

    session.undo();
    expect(engine.getState().sheets[sheetId].filters).toBeUndefined();
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({});

    session.redo();
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 4: true });
  });

  it("sorts filtered ranges by fill color with undo/redo history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Pending");
    engine.setCellInput(sheetId, 1, 1, "30");
    engine.setCellInput(sheetId, 2, 0, "Open");
    engine.setCellInput(sheetId, 2, 1, "10");
    engine.setCellInput(sheetId, 3, 0, "Closed");
    engine.setCellInput(sheetId, 3, 1, "20");
    engine.formatCells(sheetId, [{ row: 2, col: 0 }], { bgColor: "#34A853" });

    expect(session.applyRangeFilter(
      normalizeBounds({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      }),
      {},
    )).toBe(true);
    expect(session.sortRangeByColor(
      normalizeBounds({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      }),
      0,
      "bgColor",
      "#34A853",
    )).toBe(true);

    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Open");
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Pending");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Closed");
    expect(engine.getCellData(sheetId, 1, 0)?.format?.bgColor).toBe("#34A853");
    expect(engine.getState().sheets[sheetId].filters?.sort).toEqual({
      kind: "color",
      col: 0,
      target: "bgColor",
      color: "#34a853",
    });

    session.undo();
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Pending");
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Open");
    expect(engine.getCellData(sheetId, 2, 0)?.format?.bgColor).toBe("#34A853");
    expect(engine.getState().sheets[sheetId].filters?.sort).toBeUndefined();

    session.redo();
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Open");
    expect(engine.getCellData(sheetId, 1, 0)?.format?.bgColor).toBe("#34A853");
    expect(engine.getState().sheets[sheetId].filters?.sort).toEqual({
      kind: "color",
      col: 0,
      target: "bgColor",
      color: "#34a853",
    });
  });

  it("sorts filtered ranges with undo/redo history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Pending");
    engine.setCellInput(sheetId, 1, 1, "30");
    engine.setCellInput(sheetId, 2, 0, "Open");
    engine.setCellInput(sheetId, 2, 1, "10");
    engine.setCellInput(sheetId, 3, 0, "Closed");
    engine.setCellInput(sheetId, 3, 1, "20");

    expect(session.applyRangeFilter(
      normalizeBounds({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      }),
      {},
    )).toBe(true);
    expect(session.sortRangeByColumn(
      normalizeBounds({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      }),
      0,
      "asc",
    )).toBe(true);

    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Closed");
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Open");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Pending");

    session.undo();
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Pending");
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Open");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Closed");

    session.redo();
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Closed");
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Open");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Pending");
  });

  it("clears range filters without unhiding manually hidden rows", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 1, 0, "Open");
    engine.setCellInput(sheetId, 2, 0, "Closed");
    expect(engine.hideRows(sheetId, 3)).toBe(true);

    expect(session.applyRangeFilter(
      normalizeBounds({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 0 },
      }),
      { 0: { type: "equals", value: "Closed" } },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 1: true, 3: true });

    expect(session.clearRangeFilters()).toBe(true);
    expect(engine.getState().sheets[sheetId].filters).toBeUndefined();
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({});
    expect(engine.getState().sheets[sheetId].hiddenRows?.[3]).toBe(true);
    expect(engine.isRowHidden(sheetId, 3)).toBe(true);
  });

  it("reapplies active filters after data edits", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Amount");
    engine.setCellInput(sheetId, 1, 0, "12");
    engine.setCellInput(sheetId, 2, 0, "8");

    expect(session.applyRangeFilter(
      normalizeBounds({
        start: { row: 0, col: 0 },
        end: { row: 2, col: 0 },
      }),
      { 0: { type: "greaterThanOrEqual", value: 10 } },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true });

    engine.setCellInput(sheetId, 2, 0, "10");
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({});

    engine.setCellInput(sheetId, 1, 0, "5");
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 1: true });
  });

  it("starts editing from the grid on enter and commits with movement", () => {
    session.enterFromGrid();
    expect(session.getState().editingCell).toEqual({ row: 0, col: 0 });

    session.setEditValue("42");
    session.commitEditAndMove(1, 0);

    expect(cellValue(engine, session, 0, 0)).toBe(42);
    expect(session.getState().selection.activeCell).toEqual({ row: 1, col: 0 });
  });

  it("clears the selected range through the semantic session API", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "20");
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });

    session.clearSelection();

    expect(cellValue(engine, session, 0, 0)).toBeNull();
    expect(cellValue(engine, session, 0, 1)).toBeNull();
  });

  it("double-click editing targets the clicked cell", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 1, 1, "hello");

    session.doubleClickCell({ row: 1, col: 1 });

    expect(session.getState().selection.activeCell).toEqual({ row: 1, col: 1 });
    expect(session.getState().editingCell).toEqual({ row: 1, col: 1 });
    expect(session.getState().editValue).toBe("hello");
  });

  it("inserts rows above a whole-row selection and expands same-sheet ranges", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 1, 0, "20");
    engine.setCellInput(sheetId, 2, 0, "=SUM(A1:A2)");
    engine.defineNamedRange("Input", {
      sheetId,
      start: { row: 0, col: 0 },
      end: { row: 1, col: 0 },
    });

    session.setSelection({ row: 1, col: 0 }, { row: 1, col: 9 });

    expect(session.insertRowsAbove()).toBe(true);

    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("10");
    expect(engine.getCellData(sheetId, 1, 0)).toBeUndefined();
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("20");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("=SUM(A1:A3)");
    expect(engine.getNamedRange("Input")).toMatchObject({
      sheetId,
      start: { row: 0, col: 0 },
      end: { row: 2, col: 0 },
    });
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 1, col: 0 },
      end: { row: 1, col: 9 },
    });

    session.undo();
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("=SUM(A1:A2)");
    expect(engine.getNamedRange("Input")).toMatchObject({
      end: { row: 1, col: 0 },
    });
  });

  it("deletes rows and rewrites cross-sheet references", () => {
    const sheet1Id = activeSheetId(session);
    engine.setCellInput(sheet1Id, 0, 0, "10");
    engine.setCellInput(sheet1Id, 1, 0, "20");

    session.addSheet();
    const sheet2Id = activeSheetId(session);
    engine.setCellInput(sheet2Id, 0, 0, "=Sheet1!A2");
    engine.setCellInput(sheet2Id, 1, 0, "=SUM(Sheet1!A1:A2)");

    session.setActiveSheet(sheet1Id);
    session.setActiveCell({ row: 1, col: 0 });

    expect(session.deleteRows()).toBe(true);

    expect(engine.getCellData(sheet2Id, 0, 0)?.input).toBe("=#REF!");
    expect(engine.getCellData(sheet2Id, 1, 0)?.input).toBe("=SUM(Sheet1!A1:A1)");
    expect(unwrapCellValue(engine.getCellData(sheet2Id, 1, 0)?.value ?? null)).toBe(10);
  });

  it("keeps hidden rows and columns aligned through structural edits", () => {
    const sheetId = activeSheetId(session);

    expect(engine.hideRows(sheetId, 3)).toBe(true);
    expect(engine.hideColumns(sheetId, 4)).toBe(true);
    expect(engine.setFilteredRows(sheetId, [5])).toBe(true);

    expect(engine.insertRows(sheetId, 1)).toBe(true);
    expect(engine.insertColumns(sheetId, 2)).toBe(true);
    expect(engine.getState().sheets[sheetId].hiddenRows?.[4]).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows?.[6]).toBe(true);
    expect(engine.getState().sheets[sheetId].hiddenColumns?.[5]).toBe(true);

    expect(engine.deleteRows(sheetId, 0, 2)).toBe(true);
    expect(engine.deleteColumns(sheetId, 1, 2)).toBe(true);
    expect(engine.getState().sheets[sheetId].hiddenRows?.[2]).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows?.[4]).toBe(true);
    expect(engine.getState().sheets[sheetId].hiddenColumns?.[3]).toBe(true);
  });

  it("keeps range filters aligned through row structural edits", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 1, 0, "Open");
    engine.setCellInput(sheetId, 2, 0, "Closed");
    engine.setCellInput(sheetId, 3, 0, "Open");

    expect(engine.applyRangeFilter(
      sheetId,
      normalizeBounds({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 0 },
      }),
      { 0: { type: "equals", value: "Open" } },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true });

    expect(engine.insertRows(sheetId, 1)).toBe(true);
    expect(engine.getState().sheets[sheetId].filters?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 4, col: 0 },
    });
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({
      1: true,
      3: true,
    });

    expect(engine.deleteRows(sheetId, 1)).toBe(true);
    expect(engine.getState().sheets[sheetId].filters?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 3, col: 0 },
    });
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true });
  });

  it("clears range filters when structural edits delete the filtered columns", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 1, 0, "Open");
    engine.setCellInput(sheetId, 2, 0, "Closed");

    expect(engine.applyRangeFilter(
      sheetId,
      normalizeBounds({
        start: { row: 0, col: 0 },
        end: { row: 2, col: 0 },
      }),
      { 0: { type: "equals", value: "Open" } },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true });

    expect(engine.deleteColumns(sheetId, 0)).toBe(true);
    expect(engine.getState().sheets[sheetId].filters).toBeUndefined();
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({});
  });

  it("inserts columns to the left of a whole-column selection and shifts merges", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 1, "4");
    engine.setCellInput(sheetId, 0, 2, "5");
    engine.setCellInput(sheetId, 1, 2, "=SUM(B1:C1)");
    engine.setColumnWidth(sheetId, 1, 160);
    engine.mergeRange(
      sheetId,
      normalizeBounds({
        start: { row: 0, col: 1 },
        end: { row: 0, col: 2 },
      }),
    );

    session.setSelection({ row: 0, col: 1 }, { row: 19, col: 1 });

    expect(session.insertColumnsLeft()).toBe(true);

    const sheet = engine.getSheet(sheetId)!;
    expect(sheet.columnWidths[1]).toBeUndefined();
    expect(sheet.columnWidths[2]).toBe(160);
    expect(sheet.merges["0,2"]).toEqual({
      start: { row: 0, col: 2 },
      end: { row: 0, col: 3 },
    });
    expect(engine.getCellData(sheetId, 1, 3)?.input).toBe("=SUM(C1:D1)");
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 1 },
      end: { row: 19, col: 1 },
    });
  });

  it("deletes columns from the active cell and shrinks same-sheet ranges", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "3");
    engine.setCellInput(sheetId, 0, 3, "=SUM(B1:C1)");

    session.setActiveCell({ row: 0, col: 1 });

    expect(session.deleteColumns()).toBe(true);

    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("3");
    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("=SUM(B1:B1)");
    expect(unwrapCellValue(engine.getCellData(sheetId, 0, 2)?.value ?? null)).toBe(3);
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 1 });
  });

  it("localizes canonical formulas when editing an existing cell in decimal-comma mode", () => {
    const localizedEngine = new SpreadsheetEngine({
      persistence: null,
      rows: 20,
      cols: 10,
      locale: "fr-FR",
      decimalSeparator: ",",
    });
    const localizedSession = new SpreadsheetSession(localizedEngine);
    const sheetId = activeSheetId(localizedSession);

    localizedEngine.setCellInput(sheetId, 1, 1, "=SOMME(A1;B1)");
    expect(localizedEngine.getCellData(sheetId, 1, 1)?.input).toBe("=SUM(A1,B1)");

    localizedSession.doubleClickCell({ row: 1, col: 1 });

    expect(localizedSession.getState().editingCell).toEqual({ row: 1, col: 1 });
    expect(localizedSession.getState().editValue).toBe("=SOMME(A1;B1)");
  });

  it("localizes committed scalar input when editing after a locale change", () => {
    const localizedEngine = new SpreadsheetEngine({
      persistence: null,
      rows: 20,
      cols: 10,
      locale: "en-US",
    });
    const localizedSession = new SpreadsheetSession(localizedEngine);
    const sheetId = activeSheetId(localizedSession);

    localizedEngine.setCellInput(sheetId, 1, 1, "2/1/2024");
    localizedEngine.setSettings({ locale: "fr-FR" });

    localizedSession.doubleClickCell({ row: 1, col: 1 });

    expect(localizedSession.getState().editingCell).toEqual({ row: 1, col: 1 });
    expect(localizedSession.getState().editValue).toBe("1/2/2024");
  });

  it("navigates through spill children without snapping back to the anchor", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.setCellInput(sheetId, 2, 0, "3");
    engine.setCellInput(sheetId, 0, 3, "=FILTER(A1:A3,A1:A3>0)");

    session.setActiveCell({ row: 1, col: 3 });
    expect(session.getState().selection.activeCell).toEqual({ row: 1, col: 3 });

    session.navigate("down");
    expect(session.getState().selection.activeCell).toEqual({ row: 2, col: 3 });

    session.navigate("down");
    expect(session.getState().selection.activeCell).toEqual({ row: 3, col: 3 });
  });

  it("toggles text formatting through semantic commands", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "text");
    session.setActiveCell({ row: 0, col: 0 });

    session.toggleFormat("bold");
    session.toggleFormat("italic");
    session.toggleFormat("underline");
    session.toggleFormat("strikethrough");

    let cell = engine.getCellData(sheetId, 0, 0);
    expect(cell?.format).toMatchObject({
      bold: true,
      italic: true,
      underline: true,
      strikethrough: true,
    });

    session.toggleFormat("bold");
    session.toggleFormat("strikethrough");
    cell = engine.getCellData(sheetId, 0, 0);
    expect(cell?.format?.bold).toBe(false);
    expect(cell?.format?.strikethrough).toBe(false);
  });

  it("applies wrap formatting across the current selection", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "hello");
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });

    session.formatSelectedCells({ wrapStyle: "wrap" });

    expect(engine.getCellData(sheetId, 0, 0)?.format?.wrapStyle).toBe("wrap");
  });

  it("applies and clears font family formatting across the current selection", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "hello");
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });

    session.formatSelectedCells({ fontFamily: "Georgia, serif" });
    expect(engine.getCellData(sheetId, 0, 0)?.format?.fontFamily).toBe("Georgia, serif");

    session.formatSelectedCells({ fontFamily: undefined });
    expect(engine.getCellData(sheetId, 0, 0)?.format?.fontFamily).toBeUndefined();
  });

  it("applies and clears font size formatting across the current selection", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "hello");
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });

    session.formatSelectedCells({ fontSize: 18 });
    expect(engine.getCellData(sheetId, 0, 0)?.format?.fontSize).toBe(18);

    session.formatSelectedCells({ fontSize: undefined });
    expect(engine.getCellData(sheetId, 0, 0)?.format?.fontSize).toBeUndefined();
  });

  it("clears cell and border formatting through a single history-aware command", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "1000.12");
    engine.setCellInput(sheetId, 0, 1, "hello");
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });

    session.formatSelectedCells({
      bold: true,
      bgColor: "#ff00ff",
      displayFormat: "0.00E+00",
    });
    session.applyBorderPreset("all");
    expect(session.addGreaterThanConditionalFormatRule(500, { textColor: "#0b8043" })).toBe(true);

    session.clearSelectedFormatting();

    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("1000.12");
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("hello");
    expect(engine.getCellData(sheetId, 0, 0)?.format).toBeUndefined();
    expect(engine.getCellData(sheetId, 0, 1)?.format).toBeUndefined();
    expect(borderStyle(engine, session, 0, 0, "top")).toBeUndefined();
    expect(borderStyle(engine, session, 0, 0, "right")).toBeUndefined();
    expect(engine.getState().sheets[sheetId].conditionalFormats ?? []).toEqual([]);

    session.undo();

    expect(engine.getCellData(sheetId, 0, 0)?.format).toMatchObject({
      bold: true,
      bgColor: "#ff00ff",
      displayFormat: "0.00E+00",
    });
    expect(engine.getCellData(sheetId, 0, 1)?.format).toMatchObject({
      bold: true,
      bgColor: "#ff00ff",
      displayFormat: "0.00E+00",
    });
    expect(borderStyle(engine, session, 0, 0, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(engine.getState().sheets[sheetId].conditionalFormats).toHaveLength(1);
    expect(effectiveCell(engine, session, 0, 0)?.format?.textColor).toBe("#0b8043");
  });

  it("clears content and formatting together through one history entry", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "1000.12");
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });

    session.formatSelectedCells({ bold: true, bgColor: "#ff00ff" });
    session.applyBorderPreset("all");
    expect(session.addGreaterThanConditionalFormatRule(500, { textColor: "#0b8043" })).toBe(true);

    session.clearSelectedAll();

    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("");
    expect(engine.getCellData(sheetId, 0, 0)?.format).toBeUndefined();
    expect(borderStyle(engine, session, 0, 0, "top")).toBeUndefined();
    expect(engine.getState().sheets[sheetId].conditionalFormats ?? []).toEqual([]);

    session.undo();

    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("1000.12");
    expect(engine.getCellData(sheetId, 0, 0)?.format).toMatchObject({
      bold: true,
      bgColor: "#ff00ff",
    });
    expect(borderStyle(engine, session, 0, 0, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(engine.getState().sheets[sheetId].conditionalFormats).toHaveLength(1);
    expect(effectiveCell(engine, session, 0, 0)?.format?.textColor).toBe("#0b8043");
  });

  it("applies border presets across the current selection", () => {
    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });

    session.applyBorderPreset("outer");

    expect(borderStyle(engine, session, 0, 0, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 0, "left")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 1, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 1, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 1, 0, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 1, 0, "left")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 1, 1, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 1, 1, "right")).toMatchObject({ color: "#111827", width: 1 });

    session.applyBorderPreset("inner");

    expect(borderStyle(engine, session, 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 0, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 1, 1, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 1, 1, "left")).toMatchObject({ color: "#111827", width: 1 });
  });

  it("applies inner horizontal and vertical border presets independently", () => {
    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });

    session.applyBorderPreset("horizontal");

    expect(borderStyle(engine, session, 0, 0, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 1, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 1, 0, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 1, 1, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 0, "top")).toBeUndefined();
    expect(borderStyle(engine, session, 1, 1, "bottom")).toBeUndefined();

    session.applyBorderPreset("vertical");

    expect(borderStyle(engine, session, 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 1, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 1, "left")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 1, 1, "left")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 0, "left")).toBeUndefined();
    expect(borderStyle(engine, session, 1, 1, "right")).toBeUndefined();
  });

  it("applies border presets independently across disjoint ranges", () => {
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    session.addSelectionRange({ row: 0, col: 2 });

    session.applyBorderPreset("outer");

    expect(borderStyle(engine, session, 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 2, "left")).toMatchObject({ color: "#111827", width: 1 });
  });

  it("keeps border color and stroke as pending state for future applications", () => {
    session.setNextBorderColor("#ff0000");
    session.setNextBorderWidth(3);
    session.setActiveCell({ row: 0, col: 0 });
    session.applyBorderPreset("all");

    expect(session.getState().nextBorderColor).toBe("#ff0000");
    expect(session.getState().nextBorderWidth).toBe(3);
    expect(session.getState().nextBorderLineStyle).toBe("solid");
    expect(borderStyle(engine, session, 0, 0, "top")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(borderStyle(engine, session, 0, 0, "right")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(borderStyle(engine, session, 0, 0, "bottom")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(borderStyle(engine, session, 0, 0, "left")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });

    session.setActiveCell({ row: 0, col: 1 });
    session.applyBorderPreset("left");

    expect(borderStyle(engine, session, 0, 1, "left")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(borderStyle(engine, session, 0, 0, "right")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
  });

  it("applies dashed border strokes from pending session state", () => {
    session.setNextBorderColor("#ff0000");
    session.setNextBorderLineStyle("dashed");
    session.setActiveCell({ row: 0, col: 0 });

    session.applyBorderPreset("all");

    expect(session.getState().nextBorderLineStyle).toBe("dashed");
    expect(borderStyle(engine, session, 0, 0, "top")).toMatchObject({ color: "#ff0000", width: 1, lineStyle: "dashed" });
    expect(borderStyle(engine, session, 0, 0, "right")).toMatchObject({ color: "#ff0000", width: 1, lineStyle: "dashed" });
    expect(borderStyle(engine, session, 0, 0, "bottom")).toMatchObject({ color: "#ff0000", width: 1, lineStyle: "dashed" });
    expect(borderStyle(engine, session, 0, 0, "left")).toMatchObject({ color: "#ff0000", width: 1, lineStyle: "dashed" });
  });

  it("keeps inner border styles when outside borders are restyled later", () => {
    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    session.applyBorderPreset("all");
    session.setNextBorderColor("#ff0000");
    session.setNextBorderWidth(3);
    session.applyBorderPreset("outer");

    expect(borderStyle(engine, session, 0, 0, "top")).toMatchObject({ color: "#ff0000", width: 3 });
    expect(borderStyle(engine, session, 0, 0, "left")).toMatchObject({ color: "#ff0000", width: 3 });
    expect(borderStyle(engine, session, 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 0, "bottom")).toMatchObject({ color: "#111827", width: 1 });
  });

  it("keeps shared seam contributions separate for each side", () => {
    session.setActiveCell({ row: 0, col: 0 });
    session.applyBorderPreset("right");

    session.setNextBorderColor("#ff0000");
    session.setNextBorderWidth(3);
    session.setActiveCell({ row: 0, col: 1 });
    session.applyBorderPreset("left");

    expect(borderStyle(engine, session, 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 1, "left")).toMatchObject({ color: "#ff0000", width: 3 });
  });

  it("clears borders through history-aware border commands", () => {
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });

    session.applyBorderPreset("all");
    expect(borderStyle(engine, session, 0, 0, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 0, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 0, "left")).toMatchObject({ color: "#111827", width: 1 });

    session.applyBorderPreset("none");
    expect(borderStyle(engine, session, 0, 0, "top")).toBeUndefined();
    expect(borderStyle(engine, session, 0, 0, "right")).toBeUndefined();
    expect(borderStyle(engine, session, 0, 0, "bottom")).toBeUndefined();
    expect(borderStyle(engine, session, 0, 0, "left")).toBeUndefined();

    session.undo();
    expect(borderStyle(engine, session, 0, 0, "top")).toMatchObject({ color: "#111827", width: 1 });
  });

  it("proxies history operations through the semantic session API", () => {
    session.startEditing("hello");
    session.commitEdit();
    expect(cellValue(engine, session, 0, 0)).toBe("hello");

    session.undo();
    expect(cellValue(engine, session, 0, 0)).toBeNull();

    session.redo();
    expect(cellValue(engine, session, 0, 0)).toBe("hello");
  });

  it("selects and edits the merge anchor when a covered cell is activated", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "merge");
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    });

    session.setActiveCell({ row: 0, col: 1 });
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(session.getState().selection.ranges[0].end).toEqual({ row: 1, col: 1 });

    session.startEditing();
    expect(session.getState().editingCell).toEqual({ row: 0, col: 0 });
    expect(session.getState().editValue).toBe("merge");
  });

  it("exposes merge-aware read model state for app selectors", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "merge");
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    });

    expect(session.getStoredCellData(0, 0)?.input).toBe("merge");
    expect(session.getEffectiveCellData(0, 1)?.input).toBe("merge");
    expect(session.getCellMergeBounds(0, 1)).toEqual({
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    });
    expect(session.getCellMergeState(0, 1)).toEqual({
      anchor: { row: 0, col: 0 },
      isAnchor: false,
      isCovered: true,
      rowSpan: 2,
      colSpan: 2,
    });
    expect(session.getCellReadModel(0, 1)).toMatchObject({
      coord: { row: 0, col: 1 },
      anchor: { row: 0, col: 0 },
      bounds: {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 1, col: 1 },
      },
      cell: expect.objectContaining({ input: "merge" }),
      isAnchor: false,
      isCovered: true,
      isMerged: true,
    });
    expect(session.getCellReadModels({
      topLeft: { row: 0, col: 1 },
      bottomRight: { row: 0, col: 1 },
    })).toHaveLength(1);

    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    expect(session.getSelectionBounds()).toEqual({
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    });
    expect(session.isCellSelected(0, 1)).toBe(true);
    expect(session.canMergeSelection()).toBe(false);
    expect(session.hasMergeInSelection()).toBe(true);

    expect(session.hasBorderInSelection()).toBe(false);
    session.applyBorderPreset("outer");
    expect(session.hasBorderInSelection()).toBe(true);
  });

  it("navigates across merged bounds instead of entering covered cells", () => {
    const sheetId = activeSheetId(session);
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    });

    session.setActiveCell({ row: 0, col: 0 });
    session.navigate("right");
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 2 });

    session.navigate("left");
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 0 });

    session.navigate("down");
    expect(session.getState().selection.activeCell).toEqual({ row: 2, col: 0 });
  });

  it("shrinks a shift selection across merged cells by logical cell units", () => {
    const sheetId = activeSheetId(session);
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 1 },
      bottomRight: { row: 0, col: 3 },
    });

    session.setActiveCell({ row: 0, col: 0 });

    session.navigate("right", true);
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 0, col: 3 },
    });

    session.navigate("left", true);
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    });
  });

  it("shrinks a mixed merged selection back to the left merged cell", () => {
    const sheetId = activeSheetId(session);
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 0 },
    });
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 1 },
      bottomRight: { row: 0, col: 2 },
    });

    session.setActiveCell({ row: 0, col: 0 });

    session.navigate("right", true);
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 2 },
    });

    session.navigate("left", true);
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 0 },
    });
  });

  it("keeps whole-column selections constrained to the requested columns", () => {
    const sheetId = activeSheetId(session);
    const { rows } = engine.getState().config;
    engine.mergeRange(sheetId, {
      topLeft: { row: 4, col: 1 },
      bottomRight: { row: 4, col: 3 },
    });

    session.setSelection({ row: 0, col: 2 }, { row: rows - 1, col: 2 });
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 2 });
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 2 },
      end: { row: rows - 1, col: 2 },
    });

    session.extendSelection({ row: rows - 1, col: 4 });
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 2 },
      end: { row: rows - 1, col: 4 },
    });
  });

  it("keeps whole-row selections constrained to the requested rows", () => {
    const sheetId = activeSheetId(session);
    const { cols } = engine.getState().config;
    engine.mergeRange(sheetId, {
      topLeft: { row: 1, col: 4 },
      bottomRight: { row: 3, col: 4 },
    });

    session.setSelection({ row: 2, col: 0 }, { row: 2, col: cols - 1 });
    expect(session.getState().selection.activeCell).toEqual({ row: 2, col: 0 });
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 2, col: 0 },
      end: { row: 2, col: cols - 1 },
    });

    session.extendSelection({ row: 4, col: cols - 1 });
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 2, col: 0 },
      end: { row: 4, col: cols - 1 },
    });
  });

  it("merges and splits selections through session history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "keep");
    engine.setCellInput(sheetId, 0, 1, "discard");
    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });

    expect(session.mergeSelection()).toBe(true);
    expect(engine.getSheet(sheetId)?.merges[cellKey(0, 0)]).toBeDefined();
    expect(engine.getSheet(sheetId)?.cells[cellKey(0, 1)]).toBeUndefined();

    session.undo();
    expect(engine.getSheet(sheetId)?.merges).toEqual({});
    expect(engine.getSheet(sheetId)?.cells[cellKey(0, 1)]?.input).toBe("discard");

    session.redo();
    expect(engine.getSheet(sheetId)?.merges[cellKey(0, 0)]).toBeDefined();

    expect(session.splitSelection()).toBe(true);
    expect(engine.getSheet(sheetId)?.merges).toEqual({});
    expect(engine.getSheet(sheetId)?.cells[cellKey(0, 0)]?.input).toBe("keep");
  });

  it("merges selections horizontally through session history while preserving the selection bounds", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "top");
    engine.setCellInput(sheetId, 1, 0, "bottom");
    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });

    expect(session.mergeSelection("horizontal")).toBe(true);
    expect(engine.getSheet(sheetId)?.merges).toEqual({
      [cellKey(0, 0)]: {
        start: { row: 0, col: 0 },
        end: { row: 0, col: 1 },
      },
      [cellKey(1, 0)]: {
        start: { row: 1, col: 0 },
        end: { row: 1, col: 1 },
      },
    });
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });

    session.undo();
    expect(engine.getSheet(sheetId)?.merges).toEqual({});

    session.redo();
    expect(engine.getSheet(sheetId)?.merges[cellKey(1, 0)]).toBeDefined();
  });

  it("merges selections vertically through session history while preserving the selection bounds", () => {
    const sheetId = activeSheetId(session);
    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });

    expect(session.mergeSelection("vertical")).toBe(true);
    expect(engine.getSheet(sheetId)?.merges).toEqual({
      [cellKey(0, 0)]: {
        start: { row: 0, col: 0 },
        end: { row: 1, col: 0 },
      },
      [cellKey(0, 1)]: {
        start: { row: 0, col: 1 },
        end: { row: 1, col: 1 },
      },
    });
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });
  });

  it("does not merge or split disjoint multi-range selections", () => {
    const sheetId = activeSheetId(session);
    engine.mergeRange(sheetId, {
      topLeft: { row: 2, col: 2 },
      bottomRight: { row: 2, col: 3 },
    });
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    session.addSelectionRange({ row: 2, col: 2 });

    expect(session.mergeSelection()).toBe(false);
    expect(session.splitSelection()).toBe(false);
    expect(engine.getSheet(sheetId)?.merges[cellKey(2, 2)]).toBeDefined();
  });
});

describe("SpreadsheetSession formula semantics", () => {
  let engine: SpreadsheetEngine;
  let session: SpreadsheetSession;

  beforeEach(() => {
    ({ engine, session } = createHarness());
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "5");
    engine.setCellInput(sheetId, 1, 0, "10");
    engine.setCellInput(sheetId, 2, 0, "15");
    engine.setCellInput(sheetId, 1, 1, "42");
  });

  it("builds a formula from direct session ref commands", () => {
    session.startEditing("+");
    session.insertFormulaRef({ row: 1, col: 1 });
    session.finishFormulaRef();
    session.commitEdit();

    expect(engine.getCellData(activeSheetId(session), 0, 0)?.input).toBe("=B2");
    expect(cellValue(engine, session, 0, 0)).toBe(42);
  });

  it("uses arrow navigation to insert and extend refs in formula mode", () => {
    session.setActiveCell({ row: 3, col: 0 });
    session.startEditing("=SUM(");

    session.navigate("up");
    expect(session.getState().editValue).toBe("=SUM(A3");

    session.navigate("up", true);
    expect(session.getState().editValue).toBe("=SUM(A3:A2");

    session.finishFormulaRef();
    session.setEditValue("=SUM(A3:A2)");
    session.commitEdit();
    expect(cellValue(engine, session, 3, 0)).toBe(25);
  });

  it("treats semicolons as localized ref-insert separators in decimal-comma formulas", () => {
    const localizedEngine = new SpreadsheetEngine({
      persistence: null,
      rows: 20,
      cols: 10,
      locale: "fr-FR",
      decimalSeparator: ",",
    });
    const localizedSession = new SpreadsheetSession(localizedEngine);
    const sheetId = activeSheetId(localizedSession);

    localizedEngine.setCellInput(sheetId, 2, 1, "15");
    localizedEngine.setCellInput(sheetId, 3, 0, "20");
    localizedSession.setActiveCell({ row: 3, col: 1 });
    localizedSession.startEditing("=SOMME(");

    localizedSession.navigate("up");
    expect(localizedSession.getState().editValue).toBe("=SOMME(B3");

    localizedSession.insertText(";");
    localizedSession.navigate("left");
    expect(localizedSession.getState().editValue).toBe("=SOMME(B3;A4");

    localizedSession.finishFormulaRef();
    localizedSession.setEditValue("=SOMME(B3;A4)");
    localizedSession.commitEdit();
    expect(localizedEngine.getCellData(sheetId, 3, 1)?.input).toBe("=SUM(B3,A4)");
    expect(unwrapCellValue(localizedEngine.getCellData(sheetId, 3, 1)?.value ?? null)).toBe(35);
  });

  it("supports building multi-reference formulas through successive session ref inserts", () => {
    session.startEditing("=");

    session.insertFormulaRef({ row: 1, col: 1 });
    session.finishFormulaRef();
    session.setEditValue("=B2+");
    session.setEditorSelection(4);

    session.insertFormulaRef({ row: 2, col: 0 });
    expect(session.getState().editValue).toBe("=B2+A3");

    session.finishFormulaRef();
    session.commitEdit();
    expect(cellValue(engine, session, 0, 0)).toBe(57);
  });

  it("inserts a localized mid-formula reference inside a nested call", () => {
    const localizedEngine = new SpreadsheetEngine({
      persistence: null,
      rows: 20,
      cols: 10,
      locale: "fr-FR",
      decimalSeparator: ",",
    });
    const localizedSession = new SpreadsheetSession(localizedEngine);
    const sheetId = activeSheetId(localizedSession);

    localizedEngine.setCellInput(sheetId, 0, 0, "5");
    localizedEngine.setCellInput(sheetId, 1, 1, "42");
    localizedSession.setActiveCell({ row: 0, col: 2 });

    const initial = "=SI(A1>0;SOMME();0)";
    const insertPos = initial.indexOf(")");
    localizedSession.startEditing(initial);
    localizedSession.setEditorSelection(insertPos, insertPos);
    localizedSession.insertFormulaRef({ row: 1, col: 1 });

    expect(localizedSession.getState().editValue).toBe("=SI(A1>0;SOMME(B2);0)");

    localizedSession.finishFormulaRef();
    localizedSession.commitEdit();
    expect(localizedEngine.getCellData(sheetId, 0, 2)?.input).toBe("=IF(A1>0,SUM(B2),0)");
    expect(unwrapCellValue(localizedEngine.getCellData(sheetId, 0, 2)?.value ?? null)).toBe(42);
  });

  it("uses an exact named range when extending a localized nested formula reference", () => {
    const localizedEngine = new SpreadsheetEngine({
      persistence: null,
      rows: 20,
      cols: 10,
      locale: "fr-FR",
      decimalSeparator: ",",
    });
    const localizedSession = new SpreadsheetSession(localizedEngine);
    const sheetId = activeSheetId(localizedSession);

    localizedEngine.setCellInput(sheetId, 0, 0, "10");
    localizedEngine.setCellInput(sheetId, 1, 0, "15");
    localizedSession.setActiveCell({ row: 0, col: 2 });
    localizedEngine.defineNamedRange("Sales", {
      sheetId,
      start: { row: 0, col: 0 },
      end: { row: 1, col: 0 },
    });

    const initial = "=SI(1;SOMME();0)";
    const insertPos = initial.indexOf(")");
    localizedSession.startEditing(initial);
    localizedSession.setEditorSelection(insertPos, insertPos);
    localizedSession.insertFormulaRef({ row: 0, col: 0 });
    localizedSession.extendFormulaRef({ row: 1, col: 0 });

    expect(localizedSession.getState().editValue).toBe("=SI(1;SOMME(Sales);0)");

    localizedSession.finishFormulaRef();
    localizedSession.commitEdit();
    expect(localizedEngine.getCellData(sheetId, 0, 2)?.input).toBe("=IF(1,SUM(Sales),0)");
    expect(unwrapCellValue(localizedEngine.getCellData(sheetId, 0, 2)?.value ?? null)).toBe(25);
  });

  it("quotes sheet names with spaces when inserting refs across sheets", () => {
    const firstSheetId = activeSheetId(session);
    session.renameSheet(firstSheetId, "Input Data");
    engine.setCellInput(firstSheetId, 0, 0, "50");

    session.addSheet();
    const secondSheetId = activeSheetId(session);
    session.setActiveCell({ row: 0, col: 0 });
    session.startEditing("=");

    session.setActiveSheet(firstSheetId);
    session.insertFormulaRef({ row: 0, col: 0 });
    expect(session.getState().editValue).toBe("='Input Data'!A1");

    session.finishFormulaRef();
    session.setActiveSheet(secondSheetId);
    session.commitEdit();
    expect(unwrapCellValue(engine.getCellData(secondSheetId, 0, 0)?.value ?? null)).toBe(50);
  });

  it("keeps localized nested formulas intact when inserting a cross-sheet ref", () => {
    const localizedEngine = new SpreadsheetEngine({
      persistence: null,
      rows: 20,
      cols: 10,
      locale: "fr-FR",
      decimalSeparator: ",",
    });
    const localizedSession = new SpreadsheetSession(localizedEngine);
    const firstSheetId = activeSheetId(localizedSession);

    localizedSession.renameSheet(firstSheetId, "Input Data");
    localizedEngine.setCellInput(firstSheetId, 0, 0, "50");

    localizedSession.addSheet();
    const secondSheetId = activeSheetId(localizedSession);
    localizedSession.setActiveCell({ row: 0, col: 0 });

    const initial = "=SI(1;SOMME();0)";
    const insertPos = initial.indexOf(")");
    localizedSession.startEditing(initial);
    localizedSession.setEditorSelection(insertPos, insertPos);

    localizedSession.setActiveSheet(firstSheetId);
    localizedSession.insertFormulaRef({ row: 0, col: 0 });

    expect(localizedSession.getState().editValue).toBe("=SI(1;SOMME('Input Data'!A1);0)");

    localizedSession.finishFormulaRef();
    localizedSession.setActiveSheet(secondSheetId);
    localizedSession.commitEdit();
    expect(localizedEngine.getCellData(secondSheetId, 0, 0)?.input)
      .toBe("=IF(1,SUM('Input Data'!A1),0)");
    expect(unwrapCellValue(localizedEngine.getCellData(secondSheetId, 0, 0)?.value ?? null)).toBe(50);
  });
});

describe("SpreadsheetSession sheet and clipboard commands", () => {
  let engine: SpreadsheetEngine;
  let session: SpreadsheetSession;

  beforeEach(() => {
    ({ engine, session } = createHarness());
  });

  it("switches sheets through the session API", () => {
    const firstSheetId = activeSheetId(session);

    session.addSheet();
    const secondSheetId = activeSheetId(session);
    expect(secondSheetId).not.toBe(firstSheetId);

    session.renameSheet(secondSheetId, "Planning");
    expect(engine.getState().sheets[secondSheetId].name).toBe("Planning");

    session.setActiveSheet(firstSheetId);
    expect(activeSheetId(session)).toBe(firstSheetId);

    session.removeSheet(secondSheetId);
    expect(engine.getState().sheetOrder).toEqual([firstSheetId]);
  });

  it("exposes sheet tabs and commands through the sheets facet", () => {
    const firstSheetId = activeSheetId(session);
    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.sheets.getTabsModel()).toEqual({
      activeSheetId: firstSheetId,
      sheetTabs: [
        {
          id: firstSheetId,
          name: "Sheet1",
        },
      ],
    });

    expect(session.sheets.dispatch({ kind: "addSheet" })).toBe(true);
    const secondSheetId = activeSheetId(session);
    expect(secondSheetId).not.toBe(firstSheetId);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.sheets.execute({
      kind: "renameSheet",
      sheetId: secondSheetId,
      name: "Planning",
    })).toBe(true);
    expect(session.sheets.getTabsModel()).toMatchObject({
      activeSheetId: secondSheetId,
      sheetTabs: [
        { id: firstSheetId, name: "Sheet1" },
        { id: secondSheetId, name: "Planning" },
      ],
    });

    expect(session.sheets.dispatch({
      kind: "setActiveSheet",
      sheetId: firstSheetId,
    })).toBe(true);
    expect(activeSheetId(session)).toBe(firstSheetId);

    expect(session.sheets.dispatch({
      kind: "removeSheet",
      sheetId: secondSheetId,
    })).toBe(true);
    expect(engine.getState().sheetOrder).toEqual([firstSheetId]);
    expect(session.sheets.dispatch({ kind: "renameSheet", sheetId: 1 })).toBe(false);
  });

  it("copies and pastes through the session clipboard API", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "A");
    engine.setCellInput(sheetId, 0, 1, "B");

    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.copy();

    session.setActiveCell({ row: 2, col: 2 });
    session.paste();

    expect(cellValue(engine, session, 2, 2)).toBe("A");
    expect(cellValue(engine, session, 2, 3)).toBe("B");
    expect(session.getState().selection.activeCell).toEqual({ row: 2, col: 2 });
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 2, col: 2 },
      end: { row: 2, col: 3 },
    });
  });

  it("exposes clipboard commands and overlay state through the clipboard facet", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "A");
    engine.setCellInput(sheetId, 0, 1, "B");

    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.clipboard.copy();

    expect(session.clipboard.copySelectionAsTSV()).toBe("A\tB");
    expect(session.clipboard.getPayload()?.clipboardMode).toBe("copy");
    expect(session.clipboard.getOverlayModel()).toEqual({
      hasClipboard: true,
      mode: "copy",
      visible: true,
    });

    session.setActiveCell({ row: 2, col: 2 });
    session.clipboard.paste();

    expect(cellValue(engine, session, 2, 2)).toBe("A");
    expect(cellValue(engine, session, 2, 3)).toBe("B");
    expect(session.clipboard.getOverlayModel()).toEqual({
      hasClipboard: true,
      mode: "copy",
      visible: false,
    });

    expect(session.clipboard.execute({ kind: "pasteText", text: "C\tD" })).toBe(true);
    expect(cellValue(engine, session, 2, 2)).toBe("C");
    expect(cellValue(engine, session, 2, 3)).toBe("D");
  });

  it("tiles a copied single cell across the selected paste range", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Fill");

    session.setActiveCell({ row: 0, col: 0 });
    session.copy();
    session.setSelection({ row: 2, col: 2 }, { row: 3, col: 4 });
    session.paste();

    for (let row = 2; row <= 3; row += 1) {
      for (let col = 2; col <= 4; col += 1) {
        expect(unwrapCellValue(engine.getCellData(sheetId, row, col)?.value ?? null)).toBe("Fill");
      }
    }
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 2, col: 2 },
      end: { row: 3, col: 4 },
    });
  });

  it("translates formulas for each cell when pasting a copied formula into a range", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.setCellInput(sheetId, 2, 0, "3");
    engine.setCellInput(sheetId, 0, 1, "=A1*2");

    session.setActiveCell({ row: 0, col: 1 });
    session.copy();
    session.setSelection({ row: 1, col: 1 }, { row: 2, col: 1 });
    session.paste();

    expect(engine.getCellData(sheetId, 1, 1)?.input).toBe("=A2*2");
    expect(engine.getCellData(sheetId, 2, 1)?.input).toBe("=A3*2");
    expect(unwrapCellValue(engine.getCellData(sheetId, 1, 1)?.value ?? null)).toBe(4);
    expect(unwrapCellValue(engine.getCellData(sheetId, 2, 1)?.value ?? null)).toBe(6);
  });

  it("cuts and pastes across sheets", () => {
    const sheet1Id = activeSheetId(session);
    engine.setCellInput(sheet1Id, 0, 0, "42");
    session.setActiveCell({ row: 0, col: 0 });
    session.cut();

    session.addSheet();
    const sheet2Id = activeSheetId(session);
    session.setActiveCell({ row: 2, col: 2 });
    session.paste();

    expect(unwrapCellValue(engine.getCellData(sheet2Id, 2, 2)?.value ?? null)).toBe(42);
    expect(engine.getCellData(sheet1Id, 0, 0)).toBeUndefined();
  });

  it("keeps local formula refs on the source sheet when cutting formulas across sheets", () => {
    const sourceSheetId = activeSheetId(session);
    session.renameSheet(sourceSheetId, "Input Data");
    engine.setCellInput(sourceSheetId, 0, 0, "10");

    session.addSheet();
    const targetSheetId = activeSheetId(session);
    engine.setCellInput(targetSheetId, 0, 0, "100");

    session.setActiveSheet(sourceSheetId);
    engine.setCellInput(sourceSheetId, 0, 1, "=A1+Sheet2!A1");
    session.setActiveCell({ row: 0, col: 1 });
    session.cut();

    session.setActiveSheet(targetSheetId);
    session.setActiveCell({ row: 0, col: 1 });
    session.paste();

    const pasted = engine.getCellData(targetSheetId, 0, 1);
    expect(pasted?.input).toBe("='Input Data'!A1+Sheet2!A1");
    expect(unwrapCellValue(pasted?.value ?? null)).toBe(110);
    expect(engine.getCellData(sourceSheetId, 0, 1)).toBeUndefined();
  });

  it("rewrites internal and external refs when cutting a block on the same sheet", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "=A1*2");
    engine.setCellInput(sheetId, 0, 5, "=B1");

    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.cut();
    session.setActiveCell({ row: 0, col: 2 });
    session.paste();

    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
    expect(engine.getCellData(sheetId, 0, 1)).toBeUndefined();
    expect(engine.getCellData(sheetId, 0, 3)?.input).toBe("=C1*2");
    expect(engine.getCellData(sheetId, 0, 5)?.input).toBe("=D1");
    expect(unwrapCellValue(engine.getCellData(sheetId, 0, 3)?.value ?? null)).toBe(20);
    expect(unwrapCellValue(engine.getCellData(sheetId, 0, 5)?.value ?? null)).toBe(20);
  });

  it("rewrites internal and external refs when cutting a block across sheets", () => {
    const sourceSheetId = activeSheetId(session);
    engine.setCellInput(sourceSheetId, 0, 0, "10");
    engine.setCellInput(sourceSheetId, 0, 1, "=A1*2");
    engine.setCellInput(sourceSheetId, 0, 5, "=B1");

    session.addSheet();
    const targetSheetId = activeSheetId(session);
    session.setActiveSheet(sourceSheetId);
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.cut();

    session.setActiveSheet(targetSheetId);
    session.setActiveCell({ row: 0, col: 2 });
    session.paste();

    expect(engine.getCellData(targetSheetId, 0, 3)?.input).toBe("=C1*2");
    expect(engine.getCellData(sourceSheetId, 0, 5)?.input).toBe("=Sheet2!D1");
    expect(unwrapCellValue(engine.getCellData(targetSheetId, 0, 3)?.value ?? null)).toBe(20);
    expect(unwrapCellValue(engine.getCellData(sourceSheetId, 0, 5)?.value ?? null)).toBe(20);
  });

  it("lets copied formulas across sheets stay relative to the destination sheet", () => {
    const sourceSheetId = activeSheetId(session);
    engine.setCellInput(sourceSheetId, 0, 0, "10");
    engine.setCellInput(sourceSheetId, 0, 1, "=A1");

    session.addSheet();
    const targetSheetId = activeSheetId(session);
    engine.setCellInput(targetSheetId, 0, 0, "100");

    session.setActiveSheet(sourceSheetId);
    session.setActiveCell({ row: 0, col: 1 });
    session.copy();

    session.setActiveSheet(targetSheetId);
    session.setActiveCell({ row: 0, col: 1 });
    session.paste();

    const pasted = engine.getCellData(targetSheetId, 0, 1);
    expect(pasted?.input).toBe("=A1");
    expect(unwrapCellValue(pasted?.value ?? null)).toBe(100);
  });

  it("inserts copied cells by shifting target cells down and preserving refs", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 1, 0, "20");
    engine.setCellInput(sheetId, 0, 2, "=A1");
    engine.setCellInput(sheetId, 0, 4, "Copied");

    session.setActiveCell({ row: 0, col: 4 });
    session.copy();
    session.setActiveCell({ row: 0, col: 0 });

    expect(session.insertClipboardCells("down")).toBe(true);

    expect(unwrapCellValue(engine.getCellData(sheetId, 0, 0)?.value ?? null)).toBe("Copied");
    expect(unwrapCellValue(engine.getCellData(sheetId, 1, 0)?.value ?? null)).toBe(10);
    expect(unwrapCellValue(engine.getCellData(sheetId, 2, 0)?.value ?? null)).toBe(20);
    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("=A2");
    expect(unwrapCellValue(engine.getCellData(sheetId, 0, 2)?.value ?? null)).toBe(10);
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    });
  });

  it("inserts cut cells by shifting target cells and rewriting moved refs", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 1, 0, "20");
    engine.setCellInput(sheetId, 0, 2, "=A1*2");
    engine.setCellInput(sheetId, 0, 3, "=C1");
    engine.setCellInput(sheetId, 0, 4, "=A1");

    session.setActiveCell({ row: 0, col: 2 });
    session.cut();
    session.setActiveCell({ row: 0, col: 0 });

    expect(session.insertClipboardCells("down")).toBe(true);

    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("=A2*2");
    expect(unwrapCellValue(engine.getCellData(sheetId, 0, 0)?.value ?? null)).toBe(20);
    expect(unwrapCellValue(engine.getCellData(sheetId, 1, 0)?.value ?? null)).toBe(10);
    expect(engine.getCellData(sheetId, 0, 2)).toBeUndefined();
    expect(engine.getCellData(sheetId, 0, 3)?.input).toBe("=A1");
    expect(engine.getCellData(sheetId, 0, 4)?.input).toBe("=A2");
    expect(unwrapCellValue(engine.getCellData(sheetId, 0, 3)?.value ?? null)).toBe(20);
    expect(unwrapCellValue(engine.getCellData(sheetId, 0, 4)?.value ?? null)).toBe(10);
    expect(session.getState().clipboard).toBeNull();
    expect(session.getState().clipboardMode).toBeNull();
  });

  it("shifts relative refs on paste while keeping absolute refs fixed", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "20");
    engine.setCellInput(sheetId, 1, 0, "30");
    engine.setCellInput(sheetId, 3, 3, "=A1+$A1+A$1+$A$1");

    session.setSelection({ row: 3, col: 3 }, { row: 3, col: 3 });
    session.copy();
    session.setActiveCell({ row: 4, col: 4 });
    session.paste();

    expect(engine.getCellData(sheetId, 4, 4)?.input).toBe("=B2+$A2+B$1+$A$1");
  });

  it("exports displayed values as TSV and pastes quoted TSV text", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "=1+1");
    engine.setCellInput(sheetId, 0, 1, "hello\tworld");
    engine.setCellInput(sheetId, 1, 0, "line1\nline2");

    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    expect(session.copySelectionAsTSV()).toBe("2\t\"hello\tworld\"\n\"line1\nline2\"\t");

    session.setActiveCell({ row: 3, col: 3 });
    session.pasteText("1\t\"hello\tworld\"\n\"line1\nline2\"\t=1+1");

    expect(unwrapCellValue(engine.getCellData(sheetId, 3, 3)?.value ?? null)).toBe(1);
    expect(unwrapCellValue(engine.getCellData(sheetId, 3, 4)?.value ?? null)).toBe("hello\tworld");
    expect(unwrapCellValue(engine.getCellData(sheetId, 4, 3)?.value ?? null)).toBe("line1\nline2");
    expect(engine.getCellData(sheetId, 4, 4)?.input).toBe("=1+1");
    expect(unwrapCellValue(engine.getCellData(sheetId, 4, 4)?.value ?? null)).toBe(2);
    expect(session.getState().selection.activeCell).toEqual({ row: 3, col: 3 });
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 3, col: 3 },
      end: { row: 4, col: 4 },
    });
  });

  it("exports plain-text clipboard values with locale separators", () => {
    const localizedEngine = new SpreadsheetEngine({
      persistence: null,
      rows: 20,
      cols: 10,
      locale: "fr-FR",
      decimalSeparator: ",",
    });
    const localizedSession = new SpreadsheetSession(localizedEngine);
    const sheetId = activeSheetId(localizedSession);

    localizedEngine.setCellInput(sheetId, 0, 0, "1,5");
    localizedEngine.setCellInput(sheetId, 0, 1, "=A1+1,25");
    localizedEngine.setCellInput(sheetId, 1, 0, "VRAI");

    localizedSession.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });

    expect(localizedSession.copySelectionAsTSV()).toBe("1,5\t2,75\nVRAI\t");
  });

  it("turns shifted refs that move out of bounds into #REF!", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 1, "=A1");

    session.setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
    session.copy();
    session.setActiveCell({ row: 0, col: 0 });
    session.paste();

    const pasted = engine.getCellData(sheetId, 0, 0);
    expect(pasted?.input).toBe("=#REF!");
    expect(pasted?.value).toBeInstanceOf(SpreadsheetError);
    expect((pasted?.value as SpreadsheetError).type).toBe(ErrorType.REF);
  });

  it("pastes copied formula results as frozen values", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "=A1*2");

    session.setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
    session.copy();

    engine.setCellInput(sheetId, 0, 0, "25");
    session.setActiveCell({ row: 2, col: 2 });
    session.pasteSpecial("values");

    const pasted = engine.getCellData(sheetId, 2, 2);
    expect(pasted?.input).toBe("20");
    expect(unwrapCellValue(pasted?.value ?? null)).toBe(20);
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 2, col: 2 },
      end: { row: 2, col: 2 },
    });
  });

  it("pastes copied formula values as localized frozen numbers in decimal-comma mode", () => {
    const localizedEngine = new SpreadsheetEngine({
      persistence: null,
      rows: 20,
      cols: 10,
      locale: "fr-FR",
      decimalSeparator: ",",
    });
    const localizedSession = new SpreadsheetSession(localizedEngine);
    const sheetId = activeSheetId(localizedSession);

    localizedEngine.setCellInput(sheetId, 0, 0, "120000");
    localizedEngine.setCellInput(sheetId, 1, 0, "=A1/1,3");
    localizedSession.setSelection({ row: 1, col: 0 }, { row: 1, col: 0 });
    localizedSession.formatSelectedCells({ displayFormat: "#,##0.00" });
    localizedSession.copy();

    localizedSession.setActiveCell({ row: 3, col: 0 });
    localizedSession.pasteSpecial("values");

    const pasted = localizedEngine.getCellData(sheetId, 3, 0);
    expect(pasted?.input).toBe("92307,69");
    expect(unwrapCellValue(pasted?.value ?? null)).toBe(92307.69);
  });

  it("pastes formats and border configuration without replacing content", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Source");
    engine.setCellInput(sheetId, 0, 1, "Format");
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.formatSelectedCells({ bold: true, bgColor: "#ffee88" });
    session.applyBorderPreset("all");
    session.copy();

    engine.setCellInput(sheetId, 3, 3, "Keep");
    engine.setCellInput(sheetId, 3, 4, "Text");
    session.setSelection({ row: 3, col: 3 }, { row: 3, col: 4 });
    session.formatSelectedCells({ italic: true, textColor: "#123456" });
    session.applyBorderPreset("outer");

    session.setActiveCell({ row: 3, col: 3 });
    session.pasteSpecial("formats");

    expect(engine.getCellData(sheetId, 3, 3)?.input).toBe("Keep");
    expect(engine.getCellData(sheetId, 3, 4)?.input).toBe("Text");
    expect(engine.getCellData(sheetId, 3, 3)?.format).toMatchObject({
      bold: true,
      bgColor: "#ffee88",
    });
    expect(engine.getCellData(sheetId, 3, 3)?.format?.italic).toBeUndefined();
    expect(engine.getCellData(sheetId, 3, 3)?.format?.textColor).toBeUndefined();
    expect(borderStyle(engine, session, 3, 3, "top")).toMatchObject({
      color: "#111827",
      width: 1,
    });
    expect(borderStyle(engine, session, 3, 4, "right")).toMatchObject({
      color: "#111827",
      width: 1,
    });
  });

  it("pastes conditional format rules with formats and remaps relative formulas", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    expect(session.addConditionalFormatRule(
      { type: "formula", formula: "=A1>1" },
      { bgColor: "#fce8e6" },
    )).toBe(true);
    expect(session.addConditionalFormatRule(
      {
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=A1-1" },
      },
      { textColor: "#123456" },
    )).toBe(true);
    session.copy();
    expect(session.getClipboardPayload()?.clipboard.conditionalFormats).toHaveLength(2);

    engine.setCellInput(sheetId, 4, 3, "2");
    engine.setCellInput(sheetId, 5, 3, "0");
    expect(session.addGreaterThanConditionalFormatRule(
      0,
      { textColor: "#0b8043" },
      [{ start: { row: 4, col: 3 }, end: { row: 5, col: 3 } }],
    )).toBe(true);

    session.setActiveCell({ row: 4, col: 3 });
    session.pasteSpecial("formats");

    const rules = engine.getState().sheets[sheetId].conditionalFormats ?? [];
    const sourceFormulaRule = rules.find((rule) => (
      rule.condition.type === "formula"
      && rule.ranges.some((range) => range.start.row === 0 && range.start.col === 0)
    ));
    const pastedFormulaRule = rules.find((rule) => (
      rule.condition.type === "formula"
      && rule.ranges.some((range) => range.start.row === 4 && range.start.col === 3)
    ));
    const pastedOperandRule = rules.find((rule) => (
      rule.condition.type === "cellValue"
      && rule.ranges.some((range) => range.start.row === 4 && range.start.col === 3)
    ));

    expect(sourceFormulaRule?.condition).toEqual({ type: "formula", formula: "=A1>1" });
    expect(pastedFormulaRule?.condition).toEqual({ type: "formula", formula: "=D5>1" });
    expect(pastedFormulaRule?.ranges).toEqual([
      { start: { row: 4, col: 3 }, end: { row: 5, col: 3 } },
    ]);
    expect(pastedOperandRule?.condition).toEqual({
      type: "cellValue",
      operator: "greaterThan",
      value: { kind: "formula", formula: "=D5-1" },
    });
    expect(effectiveCell(engine, session, 4, 3)?.format?.bgColor).toBe("#fce8e6");
    expect(effectiveCell(engine, session, 4, 3)?.format?.textColor).toBe("#123456");
    expect(effectiveCell(engine, session, 5, 3)?.format?.bgColor).toBeUndefined();

    session.undo();
    expect(engine.getState().sheets[sheetId].conditionalFormats).toHaveLength(3);
    expect(effectiveCell(engine, session, 4, 3)?.format?.textColor).toBe("#0b8043");
  });

  it("moves conditional format coverage on cut and paste", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "9");
    engine.setCellInput(sheetId, 0, 1, "9");
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    expect(session.addGreaterThanConditionalFormatRule(5, { bgColor: "#fce8e6" })).toBe(true);

    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    session.cut();
    session.setActiveCell({ row: 0, col: 2 });
    session.paste();

    const ranges = (engine.getState().sheets[sheetId].conditionalFormats ?? [])
      .flatMap((rule) => rule.ranges);
    expect(ranges).toEqual([
      { start: { row: 0, col: 2 }, end: { row: 0, col: 2 } },
      { start: { row: 0, col: 1 }, end: { row: 0, col: 1 } },
    ]);
    expect(effectiveCell(engine, session, 0, 0)?.format?.bgColor).toBeUndefined();
    expect(effectiveCell(engine, session, 0, 1)?.format?.bgColor).toBe("#fce8e6");
    expect(effectiveCell(engine, session, 0, 2)?.format?.bgColor).toBe("#fce8e6");
  });

  it("copies and pastes owner-specific seam borders without flattening them", () => {
    session.setActiveCell({ row: 0, col: 0 });
    session.applyBorderPreset("right");

    session.setNextBorderColor("#ff0000");
    session.setNextBorderWidth(3);
    session.setActiveCell({ row: 0, col: 1 });
    session.applyBorderPreset("left");

    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.copy();

    session.setActiveCell({ row: 2, col: 2 });
    session.paste();

    expect(borderStyle(engine, session, 2, 2, "right")).toMatchObject({
      color: "#111827",
      width: 1,
      lineStyle: "solid",
    });
    expect(borderStyle(engine, session, 2, 3, "left")).toMatchObject({
      color: "#ff0000",
      width: 3,
      lineStyle: "solid",
    });
  });

  it("pastes translated formulas while preserving destination formatting", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "=A1");
    session.setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
    session.copy();

    engine.setCellInput(sheetId, 2, 2, "Placeholder");
    session.setActiveCell({ row: 2, col: 2 });
    session.formatSelectedCells({ textColor: "#00aa00" });

    session.pasteSpecial("formula");

    const pasted = engine.getCellData(sheetId, 2, 2);
    expect(pasted?.input).toBe("=B3");
    expect(pasted?.format).toMatchObject({ textColor: "#00aa00" });
  });

  it("pastes copied column widths without replacing cells", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "A");
    engine.setCellInput(sheetId, 0, 1, "B");
    session.setColumnWidth(0, 140);

    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.copy();

    session.setColumnWidth(3, 80);
    session.setColumnWidth(4, 160);
    session.setActiveCell({ row: 4, col: 3 });
    session.pasteSpecial("column-width");

    expect(engine.getState().sheets[sheetId].columnWidths[3]).toBe(140);
    expect(engine.getState().sheets[sheetId].columnWidths[4]).toBeUndefined();
    expect(engine.getCellData(sheetId, 4, 3)).toBeUndefined();
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 4, col: 3 },
      end: { row: 4, col: 4 },
    });

    session.undo();

    expect(engine.getState().sheets[sheetId].columnWidths[3]).toBe(80);
    expect(engine.getState().sheets[sheetId].columnWidths[4]).toBe(160);
  });
});

describe("SpreadsheetSession autofill", () => {
  let engine: SpreadsheetEngine;
  let session: SpreadsheetSession;

  beforeEach(() => {
    ({ engine, session } = createHarness());
  });

  it("extends formulas downward with shifted relative refs", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 1, 0, "20");
    engine.setCellInput(sheetId, 2, 0, "30");
    engine.setCellInput(sheetId, 0, 1, "=A1");

    session.setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
    session.autofillSelectionTo({ row: 2, col: 1 });

    expect(engine.getCellData(sheetId, 1, 1)?.input).toBe("=A2");
    expect(engine.getCellData(sheetId, 2, 1)?.input).toBe("=A3");
    expect(cellValue(engine, session, 1, 1)).toBe(20);
    expect(cellValue(engine, session, 2, 1)).toBe(30);
    expect(session.getState().selection.ranges[0].end).toEqual({ row: 2, col: 1 });
  });

  it("extends arithmetic series when dragging down", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");

    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    session.autofillSelectionTo({ row: 4, col: 0 });

    expect(cellValue(engine, session, 2, 0)).toBe(3);
    expect(cellValue(engine, session, 3, 0)).toBe(4);
    expect(cellValue(engine, session, 4, 0)).toBe(5);
  });

  it("extends decimal arithmetic series with normalized inputs", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "0.1");
    engine.setCellInput(sheetId, 1, 0, "0.2");

    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    session.autofillSelectionTo({ row: 4, col: 0 });

    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("0.3");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("0.4");
    expect(engine.getCellData(sheetId, 4, 0)?.input).toBe("0.5");
    expect(cellValue(engine, session, 4, 0)).toBe(0.5);
  });

  it("extends date series when dragging down", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "1/1/2024");
    engine.setCellInput(sheetId, 1, 0, "1/2/2024");

    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    session.autofillSelectionTo({ row: 4, col: 0 });

    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("1/3/2024");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("1/4/2024");
    expect(engine.getCellData(sheetId, 4, 0)?.input).toBe("1/5/2024");
    expect(cellValue(engine, session, 4, 0)).toBe(45296);
  });

  it("extends date series using locale-ordered input", () => {
    const { engine: gbEngine, session: gbSession } = createHarness("en-GB");
    const sheetId = activeSheetId(gbSession);
    gbEngine.setCellInput(sheetId, 0, 0, "1/1/2024");
    gbEngine.setCellInput(sheetId, 1, 0, "2/1/2024");

    gbSession.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    gbSession.autofillSelectionTo({ row: 3, col: 0 });

    expect(gbEngine.getCellData(sheetId, 2, 0)?.input).toBe("3/1/2024");
    expect(gbEngine.getCellData(sheetId, 3, 0)?.input).toBe("4/1/2024");
    expect(unwrapCellValue(gbEngine.getCellData(sheetId, 3, 0)?.value ?? null)).toBe(45295);
  });

  it("preserves existing slash date semantics when the date-order preference changes", () => {
    const { engine: overrideEngine } = createHarness("en-US");
    const sheetId = overrideEngine.getState().sheetOrder[0];

    overrideEngine.setCellInput(sheetId, 0, 0, "2/1/2024");
    expect(unwrapCellValue(overrideEngine.getCellData(sheetId, 0, 0)?.value ?? null)).toBe(45323);

    overrideEngine.setDateOrderPreference("dmy");

    expect(unwrapCellValue(overrideEngine.getCellData(sheetId, 0, 0)?.value ?? null)).toBe(45323);
    expect(overrideEngine.getCellData(sheetId, 0, 0)?.input).toBe("1/2/2024");
  });

  it("can undo an autofill operation", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");

    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    session.autofillSelectionTo({ row: 3, col: 0 });
    session.undo();

    expect(cellValue(engine, session, 2, 0)).toBeNull();
    expect(cellValue(engine, session, 3, 0)).toBeNull();
  });
});
