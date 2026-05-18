import { beforeEach, describe, expect, it } from "vitest";
import type { CellValue } from "@msheet/core/types";
import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import { SpreadsheetEngine } from "@msheet/workbook";
import {
  materializeFormulaResult,
  type FormulaResult,
} from "@msheet/formula/reference-value";
import { SpreadsheetSession } from "../SpreadsheetSession";

function createHarness(
  locale?: string,
  dateOrderPreference?: "browser" | "dmy" | "mdy" | "ymd",
) {
  const engine = new SpreadsheetEngine({
    persistence: null,
    rows: 20,
    cols: 10,
    locale,
    dateOrderPreference,
  });
  const session = new SpreadsheetSession(engine);
  return { engine, session };
}

function activeSheetId(session: SpreadsheetSession) {
  return session.getState().activeSheetId;
}

function unwrapCellValue(value: CellValue | FormulaResult): string | number | boolean | null | object {
  value = materializeFormulaResult(value);
  return isNumericValue(value) ? numericToApproxNumber(value) : value;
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

describe("SpreadsheetSession package", () => {
  let engine: SpreadsheetEngine;
  let session: SpreadsheetSession;

  beforeEach(() => {
    ({ engine, session } = createHarness());
  });

  it("starts editing from typed text and commits to the active cell", () => {
    session.insertText("5");
    session.insertText("0");

    expect(session.getState()).toMatchObject({
      editingCell: { row: 0, col: 0 },
      editValue: "50",
      editorSelectionStart: 2,
      editorSelectionEnd: 2,
    });

    session.commitEdit();

    expect(cellValue(engine, session, 0, 0)).toBe(50);
  });

  it("exposes display settings from the backing engine", () => {
    const engine = new SpreadsheetEngine({
      persistence: null,
      rows: 20,
      cols: 10,
      locale: "fr-FR",
      functionLanguage: "fr",
      dateOrderPreference: "dmy",
      decimalSeparator: ",",
      thousandsSeparator: " ",
    });
    const session = new SpreadsheetSession(engine);

    expect(session.getDisplaySettings()).toEqual({
      dateOrderPreference: "dmy",
      decimalSeparator: ",",
      functionLanguage: "fr",
      locale: "fr-FR",
      thousandsSeparator: " ",
    });
  });

  it("exposes grid size from the backing engine", () => {
    const { session } = createHarness();

    expect(session.getGridSize()).toEqual({
      cols: 10,
      rows: 20,
    });
  });

  it("derives toolbar action state from session and workbook state", () => {
    session.setSettings({
      currencySymbol: "€",
      dateOrderPreference: "dmy",
      decimalSeparator: ",",
      functionLanguage: "fr",
      locale: "fr-FR",
      thousandsSeparator: " ",
    });

    session.setActiveCell({ row: 3, col: 2 });
    expect(session.freezePanesAtActiveCell()).toBe(true);

    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Name");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "North");
    engine.setCellInput(sheetId, 1, 1, "42");
    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    const table = session.createTableFromSelection({ name: "SalesData" });

    const model = session.getToolbarActionsViewModel();

    expect(model.freeze).toEqual({
      frozenColumns: 2,
      frozenRows: 3,
    });
    expect(model.settings.settings).toEqual({
      currencySymbol: "€",
      dateOrderPreference: "dmy",
      decimalSeparator: ",",
      functionLanguage: "fr",
      locale: "fr-FR",
      thousandsSeparator: " ",
    });
    expect(model.table.activeTable?.id).toBe(table?.id);
    expect(model.isEditing).toBe(false);

    session.startEditing();

    expect(session.getToolbarActionsViewModel()).toMatchObject({
      isEditing: true,
      table: {
        activeTable: null,
      },
    });
  });

  it("derives toolbar formatting state from session and workbook state", () => {
    session.setSettings({
      currencySymbol: "€",
      dateOrderPreference: "dmy",
      decimalSeparator: ",",
      functionLanguage: "fr",
      locale: "fr-FR",
      thousandsSeparator: " ",
    });
    session.rememberCustomColor("#ABCDEF");

    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "42");
    session.formatSelectedCells({
      displayFormat: "#,##0.00",
      fontFamily: "Georgia, serif",
      fontSize: 18,
      textColor: "#123456",
      wrapStyle: "wrap",
    });
    session.setNextBorderColor("#445566");
    session.setNextBorderWidth(3);
    session.setNextBorderLineStyle("dashed");
    session.applyBorderPreset("outer");

    const model = session.getToolbarFormattingViewModel();

    expect(model.border).toEqual({
      hasSelectionBorders: true,
      nextBorderColor: "#445566",
      nextBorderLineStyle: "dashed",
      nextBorderWidth: 3,
    });
    expect(model.formatting).toMatchObject({
      activeCellLabel: "A1",
      currencySymbol: "€",
      customColors: ["#abcdef"],
      currentDisplayFormat: "#,##0.00",
      currentFontFamily: "Georgia, serif",
      currentFontSize: 18,
      currentWrapStyle: "wrap",
      dateOrderPreference: "dmy",
      decimalSeparator: ",",
      functionLanguage: "fr",
      locale: "fr-FR",
      thousandsSeparator: " ",
    });
    expect(model.formatting.activeCellData?.format).toMatchObject({
      displayFormat: "#,##0.00",
      fontFamily: "Georgia, serif",
      fontSize: 18,
      textColor: "#123456",
      wrapStyle: "wrap",
    });
  });

  it("creates cell display helpers for renderer cell reads", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "42");
    session.formatSelectedCells({ textColor: "#123456" });
    const cell = engine.getCellData(sheetId, 0, 0);

    const resolveDisplay = session.createCellDisplayResolver();
    const display = resolveDisplay(cell);

    expect(display.text).toBe("42");
    expect(session.getCellDisplayTextAlign(cell)).toBe("right");
    expect(session.getCellDisplayTextColor(cell, display)).toBe("#123456");
  });

  it("replaces the selected editor range when inserting text", () => {
    session.startEditing("=SUM()");
    session.setEditorSelection(5, 5);
    session.insertText("A1");

    expect(session.getState()).toMatchObject({
      editValue: "=SUM(A1)",
      editorSelectionStart: 7,
      editorSelectionEnd: 7,
    });
  });

  it("navigates and extends selections without entering edit mode", () => {
    session.navigate("right");
    session.navigate("down");

    expect(session.getState().selection.activeCell).toEqual({ row: 1, col: 1 });
    expect(session.getState().editingCell).toBeNull();

    session.navigate("left", true);
    expect(session.getState().selection).toEqual({
      activeCell: { row: 1, col: 1 },
      ranges: [
        {
          start: { row: 1, col: 1 },
          end: { row: 1, col: 0 },
        },
      ],
    });
  });

  it("freezes panes from the active cell and records document history", () => {
    session.setActiveCell({ row: 3, col: 2 });

    expect(session.freezePanesAtActiveCell()).toBe(true);
    expect(engine.getState().sheets[activeSheetId(session)]).toMatchObject({
      frozenRows: 3,
      frozenColumns: 2,
    });

    session.undo();
    expect(engine.getState().sheets[activeSheetId(session)]).toMatchObject({
      frozenRows: 0,
      frozenColumns: 0,
    });

    session.redo();
    expect(engine.getState().sheets[activeSheetId(session)]).toMatchObject({
      frozenRows: 3,
      frozenColumns: 2,
    });

    expect(session.unfreezePanes()).toBe(true);
    expect(engine.getState().sheets[activeSheetId(session)]).toMatchObject({
      frozenRows: 0,
      frozenColumns: 0,
    });
  });

  it("tracks multiple disjoint ranges and extends the most recent range", () => {
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.addSelectionRange({ row: 2, col: 2 });
    session.extendSelection({ row: 3, col: 3 });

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

  it("proxies history operations through the session API", () => {
    session.insertText("5");
    session.commitEdit();

    expect(cellValue(engine, session, 0, 0)).toBe(5);

    session.undo();
    expect(engine.getCellData(activeSheetId(session), 0, 0)).toBeUndefined();

    session.redo();
    expect(cellValue(engine, session, 0, 0)).toBe(5);
  });

  it("builds formulas from direct session reference commands", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 1, 1, "42");

    session.startEditing("+");
    session.insertFormulaRef({ row: 1, col: 1 });
    session.finishFormulaRef();
    session.commitEdit();

    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("=B2");
    expect(cellValue(engine, session, 0, 0)).toBe(42);
  });

  it("uses structured references when inserting table formula refs", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 0, 2, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "3");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "7");
    expect(engine.createTableFromRange(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 2, col: 2 },
      },
      { name: "SalesData" },
    )).not.toBeNull();

    session.setActiveCell({ row: 1, col: 2 });
    session.startEditing("=");
    session.insertFormulaRef({ row: 1, col: 1 });

    expect(session.getState().editValue).toBe("=[@Qty]");

    session.finishFormulaRef();
    session.commitEdit();

    expect(engine.getCellData(sheetId, 1, 2)?.input).toBe("=[@Qty]");
    expect(cellValue(engine, session, 1, 2)).toBe(3);
  });

  it("extracts structured table refs for formula highlighting", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 0, 2, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "3");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "7");
    expect(engine.createTableFromRange(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 2, col: 2 },
      },
      { name: "SalesData" },
    )).not.toBeNull();

    session.setActiveCell({ row: 1, col: 2 });
    session.startEditing("=[@Qty]+SUM(SalesData[Qty])");

    expect(session.getFormulaRefs()).toMatchObject([
      {
        label: "[@Qty]",
        cells: [{ row: 1, col: 1 }],
      },
      {
        label: "SalesData[Qty]",
        cells: [
          { row: 1, col: 1 },
          { row: 2, col: 1 },
        ],
      },
    ]);
  });

  it("extracts structured table spans and special-name refs for formula highlighting", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Sales Amount");
    engine.setCellInput(sheetId, 0, 2, "Tax %");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 1, 2, "1");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "20");
    engine.setCellInput(sheetId, 2, 2, "2");
    expect(engine.createTableFromRange(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 2, col: 2 },
      },
      { name: "SalesData" },
    )).not.toBeNull();

    session.setActiveCell({ row: 1, col: 2 });
    session.startEditing("=[@[Sales Amount]]+SUM(SalesData[[#Data],[Sales Amount]:[Tax %]])");

    expect(session.getFormulaRefs()).toMatchObject([
      {
        label: "[@[Sales Amount]]",
        cells: [{ row: 1, col: 1 }],
      },
      {
        label: "SalesData[[#Data],[Sales Amount]:[Tax %]]",
        cells: [
          { row: 1, col: 1 },
          { row: 1, col: 2 },
          { row: 2, col: 1 },
          { row: 2, col: 2 },
        ],
      },
    ]);
  });

  it("uses visible table bounds for structured ref formula highlighting", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 0, 2, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "3");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "7");
    const table = engine.createTableFromRange(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 2, col: 2 },
      },
      { name: "SalesData" },
    );
    expect(table).not.toBeNull();
    expect(engine.setTableStyleOptions(table!.id, { showHeaderRow: false })).not.toBeNull();

    session.setActiveCell({ row: 0, col: 2 });
    session.startEditing("=[Qty]");
    expect(session.getFormulaRefs()).toEqual([]);

    session.setActiveCell({ row: 1, col: 2 });
    session.startEditing("=SUM(SalesData[#All])+SUM(SalesData[#Headers])");

    expect(session.getFormulaRefs()).toMatchObject([
      {
        label: "SalesData[#All]",
        cells: [
          { row: 1, col: 0 },
          { row: 1, col: 1 },
          { row: 1, col: 2 },
          { row: 2, col: 0 },
          { row: 2, col: 1 },
          { row: 2, col: 2 },
        ],
      },
    ]);
  });

  it("serves and applies structured table autocomplete suggestions", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 0, 2, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "3");
    expect(engine.createTableFromRange(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 1, col: 2 },
      },
      { name: "SalesData" },
    )).not.toBeNull();

    session.setActiveCell({ row: 1, col: 2 });
    session.startEditing("=[@");
    session.setEditorSelection(3, 3);

    const currentRowResult = session.getFormulaAutocompleteResult();
    expect(currentRowResult?.suggestions).toContainEqual(expect.objectContaining({
      kind: "tableColumn",
      label: "Qty",
      detail: "",
      insertText: "[@Qty]",
    }));
    const qtyIndex = currentRowResult?.suggestions.findIndex((suggestion) =>
      suggestion.label === "Qty"
    ) ?? -1;
    expect(qtyIndex).toBeGreaterThanOrEqual(0);
    expect(session.applyFormulaAutocomplete(qtyIndex)).toBe(true);
    expect(session.getState()).toMatchObject({
      editValue: "=[@Qty]",
      editorSelectionStart: 7,
      editorSelectionEnd: 7,
    });

    session.setActiveCell({ row: 4, col: 0 });
    session.startEditing("=SalesData[");
    session.setEditorSelection(11, 11);

    const tableResult = session.getFormulaAutocompleteResult();
    expect(tableResult?.suggestions).toContainEqual(expect.objectContaining({
      kind: "structuredReference",
      label: "@ - This Row",
      detail: "",
      insertText: "SalesData[@",
      continueAutocomplete: true,
    }));
    expect(tableResult?.suggestions).toContainEqual(expect.objectContaining({
      kind: "tableColumn",
      label: "Qty",
      detail: "",
      insertText: "SalesData[Qty]",
    }));
    const thisRowIndex = tableResult?.suggestions.findIndex((suggestion) =>
      suggestion.label === "@ - This Row"
    ) ?? -1;
    expect(thisRowIndex).toBeGreaterThanOrEqual(0);
    expect(session.applyFormulaAutocomplete(thisRowIndex)).toBe(true);
    expect(session.getState()).toMatchObject({
      editValue: "=SalesData[@",
      editorSelectionStart: 12,
      editorSelectionEnd: 12,
    });

    const explicitCurrentRowResult = session.getFormulaAutocompleteResult();
    expect(explicitCurrentRowResult?.suggestions).toContainEqual(expect.objectContaining({
      kind: "tableColumn",
      label: "Qty",
      detail: "",
      insertText: "SalesData[@Qty]",
    }));
    const explicitQtyIndex = explicitCurrentRowResult?.suggestions.findIndex((suggestion) =>
      suggestion.label === "Qty"
    ) ?? -1;
    expect(explicitQtyIndex).toBeGreaterThanOrEqual(0);
    expect(session.applyFormulaAutocomplete(explicitQtyIndex)).toBe(true);
    expect(session.getState()).toMatchObject({
      editValue: "=SalesData[@Qty]",
      editorSelectionStart: 16,
      editorSelectionEnd: 16,
    });
  });

  it("uses structured table columns when extending formula refs over table columns", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "3");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "7");
    expect(engine.createTableFromRange(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 2, col: 1 },
      },
      { name: "SalesData" },
    )).not.toBeNull();

    session.setActiveCell({ row: 4, col: 0 });
    session.startEditing("=SUM(");
    session.insertFormulaRef({ row: 1, col: 1 });
    expect(session.getState().editValue).toBe("=SUM(B2");

    session.extendFormulaRef({ row: 2, col: 1 });
    expect(session.getState().editValue).toBe("=SUM(SalesData[Qty]");

    session.finishFormulaRef();
    session.setEditValue(`${session.getState().editValue})`);
    session.commitEdit();

    expect(engine.getCellData(sheetId, 4, 0)?.input).toBe("=SUM(SalesData[Qty])");
    expect(cellValue(engine, session, 4, 0)).toBe(10);
  });

  it("uses arrow navigation to insert and extend formula references", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 1, 0, "10");
    engine.setCellInput(sheetId, 2, 0, "15");
    session.setActiveCell({ row: 3, col: 0 });
    session.startEditing("=(");

    session.navigate("up");
    expect(session.getState().editValue).toBe("=(A3");

    session.navigate("up", true);
    expect(session.getState().editValue).toBe("=(A3:A2");

    session.finishFormulaRef();
    session.setEditValue("=(A3+A2)");
    session.commitEdit();

    expect(cellValue(engine, session, 3, 0)).toBe(25);
  });

  it("copies and pastes through the session clipboard API", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "A");
    engine.setCellInput(sheetId, 0, 1, "B");

    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);
    session.setActiveCell({ row: 2, col: 2 });
    session.paste();

    expect(cellValue(engine, session, 2, 2)).toBe("A");
    expect(cellValue(engine, session, 2, 3)).toBe("B");
    expect(session.getState().selection).toEqual({
      activeCell: { row: 2, col: 2 },
      ranges: [
        {
          start: { row: 2, col: 2 },
          end: { row: 2, col: 3 },
        },
      ],
    });
    expect(session.getState().clipboardOverlayVisible).toBe(false);
  });

  it("cuts and pastes across sheets", () => {
    const sourceSheetId = activeSheetId(session);
    engine.setCellInput(sourceSheetId, 0, 0, "42");
    session.setActiveCell({ row: 0, col: 0 });
    session.cut();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    session.addSheet();
    const targetSheetId = activeSheetId(session);
    session.setActiveCell({ row: 2, col: 2 });
    session.paste();

    expect(unwrapCellValue(engine.getCellData(targetSheetId, 2, 2)?.value ?? null)).toBe(42);
    expect(engine.getCellData(sourceSheetId, 0, 0)).toBeUndefined();
    expect(session.getState().clipboardOverlayVisible).toBe(false);
  });

  it("dismisses clipboard overlay without clearing clipboard data", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "A");

    session.copy();
    expect(session.getState().clipboard).not.toBeNull();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    session.dismissClipboardOverlay();
    expect(session.getState().clipboard).not.toBeNull();
    expect(session.getState().clipboardMode).toBe("copy");
    expect(session.getState().clipboardOverlayVisible).toBe(false);
  });

  it("hides clipboard overlay after undo and redo", () => {
    session.startEditing("123");
    session.commitEdit();

    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);
    session.undo();
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);
    session.redo();
    expect(session.getState().clipboardOverlayVisible).toBe(false);
  });

  it("returns stable cell and merge objects for render selectors", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "12");

    const storedCell = session.getEffectiveCellData(0, 0);
    const firstCell = session.getStableEffectiveCellData(0, 0);
    const secondCell = session.getStableEffectiveCellData(0, 0, firstCell);
    expect(firstCell).toEqual(storedCell);
    expect(firstCell).not.toBe(storedCell);
    expect(secondCell).toBe(firstCell);

    engine.setCellInput(sheetId, 0, 0, "13");
    expect(session.getStableEffectiveCellData(0, 0, firstCell)).not.toBe(firstCell);

    const firstMerge = session.getStableCellMergeState(1, 1);
    expect(session.getStableCellMergeState(1, 1, firstMerge)).toBe(firstMerge);

    session.setSelection({ row: 1, col: 1 }, { row: 1, col: 2 });
    expect(session.mergeSelection()).toBe(true);
    const merged = session.getStableCellMergeState(1, 1, firstMerge);
    expect(merged).not.toBe(firstMerge);
    expect(merged.colSpan).toBe(2);
  });

  it("adds, updates, duplicates, deletes, and restores conditional format rules", () => {
    const sheetId = activeSheetId(session);
    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });

    expect(session.addGreaterThanConditionalFormatRule(5, { bgColor: "#fce8e6" })).toBe(true);
    const firstRule = engine.getState().sheets[sheetId].conditionalFormats?.[0];
    expect(firstRule).toMatchObject({
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
      condition: {
        type: "cellValue",
        operator: "greaterThan",
        value: 5,
      },
      format: { bgColor: "#fce8e6" },
    });
    expect(firstRule?.id).toBeTruthy();

    expect(session.updateGreaterThanConditionalFormatRule(
      firstRule!.id,
      10,
      { textColor: "#0b8043" },
      [{ start: { row: 2, col: 0 }, end: { row: 3, col: 0 } }],
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].conditionalFormats?.[0]).toMatchObject({
      ranges: [{ start: { row: 2, col: 0 }, end: { row: 3, col: 0 } }],
      condition: {
        type: "cellValue",
        operator: "greaterThan",
        value: 10,
      },
      format: { textColor: "#0b8043" },
    });

    expect(session.duplicateConditionalFormatRule(firstRule!.id)).toBe(true);
    expect(engine.getState().sheets[sheetId].conditionalFormats).toHaveLength(2);

    expect(session.deleteConditionalFormatRule(firstRule!.id)).toBe(true);
    expect(engine.getState().sheets[sheetId].conditionalFormats).toHaveLength(1);

    session.undo();
    expect(engine.getState().sheets[sheetId].conditionalFormats).toHaveLength(2);
  });
});
