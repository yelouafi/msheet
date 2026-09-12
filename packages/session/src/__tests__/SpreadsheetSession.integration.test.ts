import type { DeepReadonly } from "@msheet/core/readonly";
import { beforeEach, describe, expect, it, vi } from "vitest";
import {
  createPivotRangeSource,
} from "@msheet/pivot";
import {
  SpreadsheetEngine,
} from "@msheet/workbook";
import {
  type PivotDefinition,
} from "@msheet/core/pivot-definition";
import { SpreadsheetSession } from "../SpreadsheetSession";
import { canInsertClipboardCellsFromSessionState } from "../grid-context-menu-session";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { cellKey } from "@msheet/core/cell-address";
import { getEffectiveCellData } from "@msheet/conditional-formatting";
import { createBorderEdgeKey, getCellBorderStyle } from "@msheet/core/borders";
import { normalizeBounds } from "@msheet/core/bounds";
import type { CellData, CellFormat } from "@msheet/core/types";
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
    engine.createDocumentSnapshot().sheets[activeSheetId(session)],
    { row, col },
    { functionRegistry: engine.getFormulaFunctionRegistry() },
  );
}

describe("SpreadsheetSession named-range manager", () => {
  it("creates, edits, navigates, deletes, and restores scoped names through commands", () => {
    const { engine, session } = createHarness();
    const sheet1Id = activeSheetId(session);
    const sheet2Id = engine.addSheet();
    engine.renameSheet(sheet2Id, "Inputs");
    engine.setCellInput(sheet1Id, 0, 0, "5");
    engine.setCellInput(sheet2Id, 1, 1, "11");

    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
    const workbookResult = session.namedRanges.dispatch({
      kind: "createNamedRange",
      name: "Rate",
      reference: session.namedRanges.getReadModel().selectionReference,
      scope: { kind: "workbook" },
    });
    expect(workbookResult).toMatchObject({ ok: true });

    const localResult = session.namedRanges.dispatch({
      kind: "createNamedRange",
      name: "Rate",
      reference: "='Inputs'!$B$2",
      scope: { kind: "worksheet", sheetId: sheet2Id },
    });
    expect(localResult).toMatchObject({ ok: true });
    engine.setCellInput(sheet1Id, 0, 1, "=Rate");
    engine.setCellInput(sheet2Id, 0, 1, "=Rate");
    expect(cellValue(engine, session, 0, 1)).toBe(5);
    expect(engine.getCellData(sheet2Id, 0, 1)?.value).toMatchObject({ value: 11 });

    const localItem = session.namedRanges.getReadModel().items.find(
      (item) => item.scope.kind === "worksheet",
    );
    expect(localItem).toMatchObject({
      name: "Rate",
      reference: "='Inputs'!$B$2",
      scopeSheetName: "Inputs",
    });
    expect(session.namedRanges.dispatch({
      kind: "updateNamedRange",
      id: localItem!.id,
      name: "InputRate",
      reference: "='Inputs'!$B$2:$B$3",
      scope: { kind: "worksheet", sheetId: sheet2Id },
    })).toMatchObject({ ok: true });
    expect(engine.getCellData(sheet2Id, 0, 1)?.input).toBe("=InputRate");

    const renamed = session.namedRanges.getReadModel().items.find(
      (item) => item.name === "InputRate",
    )!;
    expect(session.namedRanges.dispatch({
      kind: "navigateToNamedRange",
      id: renamed.id,
    })).toEqual({ ok: true, id: renamed.id });
    expect(session.getState()).toMatchObject({
      activeSheetId: sheet2Id,
      selection: {
        activeCell: { row: 1, col: 1 },
        ranges: [{ start: { row: 1, col: 1 }, end: { row: 2, col: 1 } }],
      },
    });

    expect(session.namedRanges.dispatch({
      kind: "deleteNamedRange",
      id: renamed.id,
    })).toEqual({ ok: true });
    expect(engine.getNamedRange("InputRate", sheet2Id)).toBeUndefined();
    session.undo();
    expect(engine.getNamedRange("InputRate", sheet2Id)).toBeDefined();
    session.redo();
    expect(engine.getNamedRange("InputRate", sheet2Id)).toBeUndefined();
  });

  it("validates names, scope collisions, and references", () => {
    const { session } = createHarness();
    const create = (name: string, reference = "='Sheet1'!$A$1") => (
      session.namedRanges.dispatch({
        kind: "createNamedRange",
        name,
        reference,
        scope: { kind: "workbook" },
      })
    );
    expect(create("A1")).toEqual({ ok: false, code: "invalidName" });
    expect(create("RC")).toEqual({ ok: false, code: "invalidName" });
    expect(create("R1C")).toEqual({ ok: false, code: "invalidName" });
    expect(create("Valid", "Missing!A1")).toEqual({ ok: false, code: "unknownSheet" });
    expect(create("Valid")).toMatchObject({ ok: true });
    expect(create("valid")).toEqual({ ok: false, code: "duplicateName" });
  });

  it("keeps an existing name's scope immutable, like Excel", () => {
    const { engine, session } = createHarness();
    const sheet1Id = activeSheetId(session);
    const sheet2Id = engine.addSheet();
    engine.setCellInput(sheet1Id, 0, 0, "5");
    engine.setCellInput(sheet2Id, 0, 0, "11");
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
      scope: { kind: "workbook" },
    })).toBe(true);
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet2Id,
      start: { row: 0, col: 0 },
      scope: { kind: "worksheet", sheetId: sheet2Id },
    })).toBe(true);
    engine.setCellInput(sheet2Id, 0, 1, "=Rate");
    expect(unwrapCellValue(engine.getCellData(sheet2Id, 0, 1)?.value ?? null)).toBe(11);

    const local = session.namedRanges.getReadModel().items.find(
      (item) => item.scope.kind === "worksheet",
    );
    expect(local).toBeDefined();
    expect(session.namedRanges.dispatch({
      kind: "updateNamedRange",
      id: local!.id,
      name: "InputRate",
      reference: local!.reference,
      scope: { kind: "worksheet", sheetId: sheet1Id },
    })).toEqual({ ok: false, code: "scopeChangeNotAllowed" });

    expect(engine.getCellData(sheet2Id, 0, 1)?.input).toBe("=Rate");
    expect(unwrapCellValue(engine.getCellData(sheet2Id, 0, 1)?.value ?? null)).toBe(11);
    expect(engine.getNamedRange("Rate", sheet2Id)).toMatchObject({
      sheetId: sheet2Id,
      scope: { kind: "worksheet", sheetId: sheet2Id },
    });
    expect(engine.getNamedRange("InputRate", sheet1Id)).toBeUndefined();
  });

  it("keeps broken names visible and repairable in the manager read model", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 2, 0, "25");
    expect(engine.defineNamedRange("Budget", {
      sheetId,
      start: { row: 2, col: 0 },
    })).toBe(true);
    expect(engine.deleteRows(sheetId, 2, 1)).toBe(true);

    const broken = session.namedRanges.getReadModel().items.find(
      (item) => item.name === "Budget",
    );
    expect(broken).toMatchObject({
      reference: "=#REF!",
      hasReferenceError: true,
    });
    expect(session.namedRanges.dispatch({
      kind: "navigateToNamedRange",
      id: broken!.id,
    })).toEqual({ ok: false, code: "notFound" });

    expect(session.namedRanges.dispatch({
      kind: "updateNamedRange",
      id: broken!.id,
      name: "Budget",
      reference: "='Sheet1'!$A$1",
      scope: { kind: "workbook" },
    })).toMatchObject({ ok: true });
    expect(engine.getNamedRange("Budget")?.referenceError).toBeUndefined();
  });

  it("audits formula values, comments, and table names, with batch deletion", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Region");
    engine.setCellInput(sheetId, 1, 0, "East");
    expect(engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 0 },
    }, { name: "SalesTable" })).toBeTruthy();
    expect(session.namedRanges.dispatch({
      kind: "createNamedRange",
      name: "TaxRate",
      reference: "=0.2",
      scope: { kind: "workbook" },
      comment: "FY26 planning rate",
    })).toMatchObject({ ok: true });
    engine.setCellInput(sheetId, 3, 3, "9");
    session.selection.setActiveCell({ row: 3, col: 3 });
    expect(engine.defineNamedFormula("CurrentCell", {
      refersTo: "=A1",
      baseSheetId: sheetId,
      baseCell: { row: 0, col: 0 },
    })).toBe(true);

    expect(session.namedRanges.getReadModel().items).toEqual(expect.arrayContaining([
      expect.objectContaining({
        kind: "definedName",
        name: "TaxRate",
        reference: "=0.2",
        value: "0.2",
        comment: "FY26 planning rate",
      }),
      expect.objectContaining({
        name: "CurrentCell",
        value: "9",
        hasError: false,
      }),
      expect.objectContaining({
        kind: "tableName",
        managedBy: "table",
        name: "SalesTable",
        editable: true,
        definitionEditable: false,
        removable: false,
        value: "{...}",
      }),
    ]));

    expect(session.namedRanges.dispatch({
      kind: "renameTableName",
      id: session.namedRanges.getReadModel().items.find(
        (item) => item.kind === "tableName",
      )!.id,
      name: "RevenueTable",
    })).toEqual(expect.objectContaining({ ok: true }));
    expect(engine.getTable("RevenueTable")?.name).toBe("RevenueTable");

    for (const name of ["FirstName", "SecondName"]) {
      expect(session.namedRanges.dispatch({
        kind: "createNamedRange",
        name,
        reference: "='Sheet1'!$A$1",
        scope: { kind: "workbook" },
      })).toMatchObject({ ok: true });
    }
    const ids = session.namedRanges.getReadModel().items
      .filter((item) => item.name === "FirstName" || item.name === "SecondName")
      .map((item) => item.id);
    expect(session.namedRanges.dispatch({
      kind: "deleteNamedRanges",
      ids,
    })).toEqual({ ok: true });
    expect(engine.getNamedRange("FirstName")).toBeUndefined();
    expect(engine.getNamedRange("SecondName")).toBeUndefined();
    session.undo();
    expect(engine.getNamedRange("FirstName")).toBeDefined();
    expect(engine.getNamedRange("SecondName")).toBeDefined();
  });

  it("accepts explicit edge-to-edge rectangles and rejects whole-axis shorthand", () => {
    const { session } = createHarness();
    const create = (name: string, reference: string) => session.namedRanges.dispatch({
      kind: "createNamedRange",
      name,
      reference,
      scope: { kind: "workbook" },
    });

    expect(create("FullColumnRectangle", "A1:A20")).toMatchObject({ ok: true });
    expect(create("FullRowRectangle", "A1:J1")).toMatchObject({ ok: true });
    expect(create("FullGridRectangle", "A1:J20")).toMatchObject({ ok: true });
    expect(create("WholeColumns", "A:A")).toEqual({ ok: false, code: "invalidReference" });
    expect(create("WholeRows", "1:1")).toEqual({ ok: false, code: "invalidReference" });
    expect(create("QualifiedWholeColumns", "='Sheet1'!$A:$A")).toEqual({
      ok: false,
      code: "invalidReference",
    });
    expect(create("QualifiedWholeRows", "='Sheet1'!$1:$1")).toEqual({
      ok: false,
      code: "invalidReference",
    });
  });
});

describe("SpreadsheetSession status bar", () => {
  it("summarizes non-empty and numeric cells in the selection", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 1, 0, "20");
    engine.setCellInput(sheetId, 2, 0, "North");
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 0 });

    expect(session.statusBar.getReadModel()).toEqual({
      mode: "ready",
      selection: {
        average: 15,
        countNonBlank: 3,
        countNumbers: 2,
        maximum: 20,
        minimum: 10,
        sum: 30,
      },
    });

    session.editor.startEditing("10");
    expect(session.statusBar.getReadModel().mode).toBe("edit");
  });

  it("does not scan beyond the used range", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 1, 1, "7");
    session.selection.setRange({ row: 0, col: 0 }, { row: 19, col: 9 });

    expect(session.statusBar.getReadModel().selection).toEqual({
      average: 7,
      countNonBlank: 1,
      countNumbers: 1,
      maximum: 7,
      minimum: 7,
      sum: 7,
    });
  });

  it("summarizes large sparse selections without a dense coordinate scan", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 20_000, cols: 2 });
    const session = new SpreadsheetSession(engine);
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "5");
    engine.setCellInput(sheetId, 19_999, 1, "7");
    session.selection.setRange({ row: 0, col: 0 }, { row: 19_999, col: 1 });

    expect(session.statusBar.getReadModel().selection).toEqual({
      average: 6,
      countNonBlank: 2,
      countNumbers: 2,
      maximum: 7,
      minimum: 5,
      sum: 12,
    });
  });

  it("stops large-selection aggregation at the sparse scan budget", () => {
    const seedEngine = new SpreadsheetEngine({ persistence: null, rows: 20_000, cols: 2 });
    const sheetId = seedEngine.getState().sheetOrder[0]!;
    const document = seedEngine.createWorkbookDocument();
    const sheet = document.sheets[sheetId]!;

    for (let row = 0; row <= 10_000; row += 1) {
      sheet.cells[cellKey(row, 1)] = {
        input: "1",
        value: { kind: "number", value: 1 },
      };
    }
    const engine = SpreadsheetEngine.fromDocument(document, { persistence: null });
    const session = new SpreadsheetSession(engine);
    session.selection.setRange({ row: 0, col: 0 }, { row: 19_999, col: 1 });

    expect(session.statusBar.getReadModel()).toEqual({
      limitReached: true,
      mode: "ready",
      selection: null,
    });
  });

  it("exposes an unambiguous workbook number format for numeric summaries", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "0.125");
    engine.setCellInput(sheetId, 1, 0, "0.375");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    session.toolbar.formatSelectedCells({ displayFormat: "0.00%" });

    expect(session.statusBar.getReadModel().selection).toMatchObject({
      average: 0.25,
      displayFormat: "0.00%",
      sum: 0.5,
    });

    session.selection.setRange({ row: 1, col: 0 }, { row: 1, col: 0 });
    session.toolbar.formatSelectedCells({ displayFormat: "0.000" });
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    expect(session.statusBar.getReadModel().selection).not.toHaveProperty("displayFormat");
  });

  it("pins mixed, blank, formula-result, and error semantics", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "North");
    engine.setCellInput(sheetId, 1, 0, "=1+2");
    engine.setCellInput(sheetId, 2, 0, "=1/0");
    engine.setCellInput(sheetId, 4, 0, "5");
    session.selection.setRange({ row: 0, col: 0 }, { row: 4, col: 0 });

    expect(session.statusBar.getReadModel().selection).toEqual({
      average: 4,
      countNonBlank: 4,
      countNumbers: 2,
      maximum: 5,
      minimum: 3,
      sum: 8,
    });

    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
    expect(session.statusBar.getReadModel().selection).toEqual({
      average: null,
      countNonBlank: 1,
      countNumbers: 0,
      maximum: null,
      minimum: null,
      sum: null,
    });

    session.selection.setRange({ row: 3, col: 0 }, { row: 3, col: 0 });
    expect(session.statusBar.getReadModel().selection).toBeNull();
  });

  it("counts overlapping and disjoint multi-ranges only once per cell", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "2");
    engine.setCellInput(sheetId, 1, 0, "4");
    engine.setCellInput(sheetId, 2, 0, "8");
    engine.setCellInput(sheetId, 0, 2, "East");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    session.selection.addRange({ row: 1, col: 0 }, { row: 2, col: 0 });
    session.selection.addRange({ row: 0, col: 2 });

    expect(session.statusBar.getReadModel().selection).toEqual({
      average: 14 / 3,
      countNonBlank: 4,
      countNumbers: 3,
      maximum: 8,
      minimum: 2,
      sum: 14,
    });
  });
});

describe("SpreadsheetSession editing lifecycle", () => {
  let engine: SpreadsheetEngine;
  let session: SpreadsheetSession;

  beforeEach(() => {
    ({ engine, session } = createHarness());
  });

  it("starts editing when text is inserted into the active cell", () => {
    session.editor.insertText("5");
    session.editor.insertText("0");

    expect(session.getState().editingCell).toEqual({ row: 0, col: 0 });
    expect(session.getState().editValue).toBe("50");
    expect(session.getState()).toMatchObject({
      editorSelectionStart: 2,
      editorSelectionEnd: 2,
    });

    session.editor.commitEdit();
    expect(cellValue(engine, session, 0, 0)).toBe(50);
  });

  it("replaces the selected editor range when inserting text", () => {
    session.editor.startEditing("=SUM()");
    session.editor.setEditorSelection(5, 5);
    session.editor.insertText("A1");

    expect(session.getState().editValue).toBe("=SUM(A1)");
    expect(session.getState()).toMatchObject({
      editorSelectionStart: 7,
      editorSelectionEnd: 7,
    });
  });

  it("commits multiline text as a literal string value", () => {
    session.editor.startEditing("hello");
    session.editor.insertText("\nworld");

    expect(session.getState().editValue).toBe("hello\nworld");
    expect(session.getState()).toMatchObject({
      editorSelectionStart: 11,
      editorSelectionEnd: 11,
    });

    session.editor.commitEdit();

    const cell = engine.getCellData(activeSheetId(session), 0, 0);
    expect(cell?.input).toBe("hello\nworld");
    expect(unwrapCellValue(cell?.value ?? null)).toBe("hello\nworld");
  });

  it("finishes active formula ref insertion before accepting more typed text", () => {
    session.editor.startEditing("=");
    session.editor.insertFormulaRef({ row: 0, col: 0 });
    expect(session.getState().formulaRefAnchor).toEqual({ row: 0, col: 0 });

    session.editor.insertText("+");
    expect(session.getState().formulaRefAnchor).toBeNull();
    expect(session.getState().editValue).toBe("=A1+");
    expect(session.getState()).toMatchObject({
      editorSelectionStart: 4,
      editorSelectionEnd: 4,
    });
  });

  it("resets logical editor selection when editing is cancelled", () => {
    session.editor.startEditing("hello");
    session.editor.setEditorSelection(1, 4);

    session.editor.cancelEdit();

    expect(session.getState().editingCell).toBeNull();
    expect(session.getState()).toMatchObject({
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
    });
  });

  it("serves formula autocomplete and applies a selected suggestion", () => {
    session.editor.startEditing("=SU");
    session.editor.setEditorSelection(3, 3);

    const result = session.editor.getFormulaAutocompleteResult();
    const sumIndex = result?.suggestions.findIndex((suggestion) => suggestion.label === "SUM") ?? -1;

    expect(sumIndex).toBeGreaterThanOrEqual(0);
    expect(session.editor.applyFormulaAutocomplete(sumIndex)).toBe(true);
    expect(session.getState()).toMatchObject({
      editValue: "=SUM(",
      editorSelectionStart: 5,
      editorSelectionEnd: 5,
    });
  });

  it("owns formula assist selection state", () => {
    session.editor.startEditing("=SU");
    session.editor.setEditorSelection(3, 3);

    const result = session.editor.getFormulaAutocompleteResult();
    const sumIndex = result?.suggestions.findIndex((suggestion) => suggestion.label === "SUM") ?? -1;
    expect(sumIndex).toBeGreaterThanOrEqual(0);

    session.editor.setFormulaAutocompleteIndex(sumIndex);
    expect(session.editor.getFormulaAssistState()).toEqual({
      autocompleteIndex: sumIndex,
      signatureOptionIndex: -1,
    });
    expect(session.editor.getFormulaAssistModel().autocomplete).toMatchObject({
      activeIndex: sumIndex,
      result,
    });

    expect(session.editor.applyFormulaAutocomplete()).toBe(true);
    expect(session.getState()).toMatchObject({
      editValue: "=SUM(",
      formulaAutocompleteIndex: -1,
      formulaSignatureOptionIndex: -1,
    });

    session.editor.setFormulaSignatureOptionIndex(2);
    expect(session.editor.getFormulaAssistState()).toEqual({
      autocompleteIndex: -1,
      signatureOptionIndex: 2,
    });
    expect(session.editor.getFormulaAssistModel()).toMatchObject({
      argumentSeparator: ",",
      autocomplete: {
        activeIndex: 0,
        result: null,
      },
    });

    session.editor.setFormulaAutocompleteIndex(0);
    session.editor.setFormulaSignatureOptionIndex(3);
    session.editor.setEditorSelection(5, 5, true);
    expect(session.editor.getFormulaAssistState()).toEqual({
      autocompleteIndex: -1,
      signatureOptionIndex: -1,
    });
  });

  it("handles formula assist keyboard navigation and apply actions", () => {
    session.editor.startEditing("=SU");
    session.editor.setEditorSelection(3, 3);

    const result = session.editor.getFormulaAutocompleteResult();
    expect(result?.suggestions.length).toBeGreaterThan(1);
    session.editor.setFormulaAutocompleteIndex(0);

    expect(session.editor.handleFormulaAssistKey({ key: "ArrowDown" })).toBe(true);
    expect(session.editor.getFormulaAssistState().autocompleteIndex).toBe(1);
    expect(session.editor.handleFormulaAssistKey({ key: "ArrowUp" })).toBe(true);
    expect(session.editor.getFormulaAssistState().autocompleteIndex).toBe(0);
    expect(session.editor.handleFormulaAssistKey({ key: "Escape" })).toBe(true);
    expect(session.editor.getFormulaAssistState().autocompleteIndex).toBe(-1);

    session.editor.setFormulaAutocompleteIndex(0);
    expect(session.editor.handleFormulaAssistKey({ key: "Tab" })).toBe(true);
    expect(session.getState().editValue).toBe("=SUM(");

    session.editor.startEditing("=SUBTOTAL(");
    session.editor.setEditorSelection(10, 10);

    expect(session.editor.handleFormulaAssistKey({ key: "ArrowDown" })).toBe(true);
    expect(session.editor.getFormulaAssistState()).toEqual({
      autocompleteIndex: -1,
      signatureOptionIndex: 1,
    });
    expect(session.editor.handleFormulaAssistKey({ key: "Tab" })).toBe(true);
    expect(session.getState().editValue).toBe("=SUBTOTAL(2");
  });

  it("serves signature option help and applies a selected option", () => {
    session.editor.startEditing("=SUBTOTAL(10,A1:A3)");
    session.editor.setEditorSelection(12, 12);

    const help = session.editor.getFormulaSignatureHelpResult();
    const optionState = session.editor.getFormulaSignatureOptionState();

    expect(help).toMatchObject({
      functionId: "subtotal",
      activeParameterIndex: 0,
    });
    expect(optionState?.options.some((option) => option.value === "109")).toBe(true);
    expect(session.editor.applyFormulaSignatureOption("109")).toBe(true);
    expect(session.getState()).toMatchObject({
      editValue: "=SUBTOTAL(109,A1:A3)",
      editorSelectionStart: 13,
      editorSelectionEnd: 13,
    });
  });

  it("extracts formula refs and text segments from the current edit buffer", () => {
    const sheetId = activeSheetId(session);
    session.selection.setRange({ row: 1, col: 1 }, { row: 2, col: 2 });
    expect(session.goTo.defineNamedRange("Sales")).toBe(true);

    session.selection.setActiveCell({ row: 0, col: 0 });
    session.editor.startEditing("=SUM(Sales)+A1");

    const refs = session.editor.getFormulaRefs();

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

    expect(session.editor.getFormulaRefTextSegments(refs)).toEqual([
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
    expect(session.selection.getFocusCell()).toEqual({ row: 1, col: 1 });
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

    session.editor.startEditing("draft");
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

    session.editor.startEditing("draft");
    expect(session.selection.prepareBodyContextMenuSelection(
      { row: 4, col: 5 },
      false,
    )).toBe(false);
    expect(session.getState().editingCell).toEqual({ row: 2, col: 3 });
    expect(session.getState().editValue).toBe("draft");
  });

  it("selects a renderer table range and commits a pending non-formula edit", () => {
    session.editor.startEditing("42");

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
    session.editor.startEditing("=SUM(");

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

    session.selection.setRange({ row: 1, col: 1 }, { row: 2, col: 2 });

    expect(session.goTo.defineNamedRange("Block")).toBe(true);
    expect(engine.getNamedRange("Block")).toEqual({
      name: "Block",
      sheetId,
      start: { row: 1, col: 1 },
      end: { row: 2, col: 2 },
    });

    session.selection.setActiveCell({ row: 0, col: 0 });

    expect(session.goTo.goTo("Block").ok).toBe(true);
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

    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 1 });

    expect(session.tables.getCreateRangeLabel()).toBe("=$A$1:$B$3");

    const table = session.tables.createFromSelection({ name: "SalesData" });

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

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getTable("SalesData")).toBeUndefined();
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("North");

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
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
    session.selection.setActiveCell({ row: 1, col: 1 });

    expect(session.tables.getCreateRangeLabel()).toBe("=$A$1:$B$2");

    const table = session.tables.createFromSelection();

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

    const result = session.tables.createFromReference("=$A$1:$B$2", { hasHeaders: false });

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

    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
    expect(session.tables.createFromSelection({ name: "SalesData" })).not.toBeNull();
    const undoDepth = session.getState().undoStack.length;

    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
    session.selection.addRange({ row: 2, col: 2 });
    expect(session.tables.createFromSelection({ name: "OtherData" })).toBeNull();
    expect(session.getState().undoStack).toHaveLength(undoDepth);

    session.selection.setRange({ row: 1, col: 0 }, { row: 2, col: 1 });
    expect(session.tables.createFromSelection({ name: "Overlap" })).toBeNull();
    expect(session.getState().undoStack).toHaveLength(undoDepth);

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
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

    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
    const table = session.tables.createFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();

    const resized = session.tables.resize(table!.id, {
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

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getTable(table!.id)?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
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

    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 1 });
    const table = session.tables.createFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();
    const undoDepth = session.getState().undoStack.length;

    expect(session.tables.rename(table!.id, "A1")).toBe(false);
    expect(session.getState().undoStack).toHaveLength(undoDepth);

    expect(session.tables.rename(table!.id, "Q1Sales")).toBe(true);
    expect(engine.getTable("Q1Sales")?.id).toBe(table!.id);

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getTable("SalesData")?.id).toBe(table!.id);
    expect(engine.getTable("Q1Sales")).toBeUndefined();

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(engine.getTable("Q1Sales")?.id).toBe(table!.id);

    expect(engine.setFilterTargetColumnCriterion(
      { kind: "table", sheetId, tableId: table!.id },
      0,
      { type: "equals", value: "Open" },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({ 2: true });

    expect(session.tables.remove(table!.id)).toBe(true);
    expect(engine.getTable(table!.id)).toBeUndefined();
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({});

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getTable("Q1Sales")?.filter?.criteria[0]).toEqual({
      type: "equals",
      value: "Open",
    });
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({ 2: true });

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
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

    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 1 });
    const table = session.tables.createFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();

    expect(session.tables.setTotalRow(table!.id, true)).toMatchObject({
      showTotals: true,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      },
    });
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Total");

    const setTotalCommand = session.tables.createSetColumnTotalCommand(
      table!.id,
      1,
      "sum",
    );
    expect(setTotalCommand).toEqual({
      kind: "setTableColumnTotal",
      tableId: table!.id,
      columnIndex: 1,
      totalFunction: "sum",
    });

    expect(session.tables.dispatchTotalRowCommand(setTotalCommand)).toBe(true);
    expect(engine.getTable(table!.id)?.columns[1].total)
      .toEqual({ function: "sum" });
    expect(engine.getCellData(sheetId, 3, 1)?.input).toBe("=SUBTOTAL(109,[Amount])");
    expect(cellValue(engine, session, 3, 1)).toBe(30);

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getTable(table!.id)?.columns[1].total).toBeUndefined();
    expect(engine.getCellData(sheetId, 3, 1)).toBeUndefined();

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(engine.getCellData(sheetId, 3, 1)?.input).toBe("=SUBTOTAL(109,[Amount])");

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getTable(table!.id)?.showTotals).toBeUndefined();
    expect(engine.getCellData(sheetId, 3, 0)).toBeUndefined();

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(engine.getTable(table!.id)?.showTotals).toBe(true);
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Total");
  });

  it("updates table style options through document history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "10");

    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
    const table = session.tables.createFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();

    expect(session.tables.setStyleOptions(table!.id, {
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

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getTable(table!.id)?.style).toMatchObject({
      showFilterButtons: true,
      bandedRows: true,
      firstColumn: false,
    });

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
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

    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 1 });
    const table = session.tables.createFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();

    const target = { kind: "table" as const, sheetId, tableId: table!.id };
    expect(session.filters.setFilterTargetColumnCriterion(target, 0, { type: "equals", value: "Tea" })).toBe(true);
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({ 2: true });

    expect(session.tables.setStyleOptions(table!.id, {
      showHeaderRow: false,
      showFilterButtons: true,
    })?.style).toMatchObject({
      showHeaderRow: false,
      showFilterButtons: false,
    });
    expect(engine.getTable(table!.id)?.filter).toBeUndefined();
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({});

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getTable(table!.id)?.style).toMatchObject({
      showHeaderRow: true,
      showFilterButtons: true,
    });
    expect(engine.getTable(table!.id)?.filter?.criteria[0]).toEqual({ type: "equals", value: "Tea" });
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({ 2: true });

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(engine.getTable(table!.id)?.style).toMatchObject({
      showHeaderRow: false,
      showFilterButtons: false,
    });
    expect(engine.getTable(table!.id)?.filter).toBeUndefined();
    expect(engine.getState().sheets[sheetId]?.filteredRows).toEqual({});
    expect(session.filters.setFilterTargetColumnCriterion(target, 0, { type: "equals", value: "Tea" })).toBe(false);
    expect(session.filters.sortFilterTargetByColumn(target, 0, "asc")).toBe(false);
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

    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 1 });
    const table = session.tables.createFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();
    expect(session.tables.setTotalRow(table!.id, true)).not.toBeNull();
    expect(session.tables.setColumnTotal(table!.id, 1, "sum")).not.toBeNull();

    session.selection.setActiveCell({ row: 1, col: 0 });
    expect(session.tables.canEditActiveRows()).toBe(true);
    expect(session.tables.insertRowsBelow()).toBe(true);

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

    expect(session.tables.deleteRows()).toBe(true);
    expect(engine.getTable(table!.id)?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 3, col: 1 },
    });
    expect(engine.getCellData(sheetId, 3, 1)?.input).toBe("=SUBTOTAL(109,[Amount])");

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getTable(table!.id)?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 4, col: 1 },
    });
    expect(engine.getCellData(sheetId, 4, 1)?.input).toBe("=SUBTOTAL(109,[Amount])");

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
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

    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 3 });
    const table = session.tables.createFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();

    session.selection.setActiveCell({ row: 1, col: 3 });
    session.editor.startEditing("=[@Qty]*[@Price]");
    session.editor.commitEdit();
    expect(session.tables.setTotalRow(table!.id, true)).not.toBeNull();
    expect(session.tables.setColumnTotal(table!.id, 3, "sum")).not.toBeNull();

    session.selection.setActiveCell({ row: 1, col: 0 });
    session.selection.tab();
    expect(session.getState().selection.activeCell).toEqual({ row: 1, col: 1 });

    session.selection.setActiveCell({ row: 1, col: 3 });
    session.selection.tab();
    expect(session.getState().selection.activeCell).toEqual({ row: 2, col: 0 });

    session.selection.tab(true);
    expect(session.getState().selection.activeCell).toEqual({ row: 1, col: 3 });

    session.selection.setActiveCell({ row: 2, col: 3 });
    session.selection.tab();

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

    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
    const table = session.tables.createFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();

    session.selection.setActiveCell({ row: 1, col: 1 });
    session.editor.startEditing("3");
    session.editor.commitEditAndMove(0, 1);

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

    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
    const table = session.tables.createFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();
    expect(session.tables.setTotalRow(table!.id, true)).not.toBeNull();
    expect(session.tables.setColumnTotal(table!.id, 2, "sum")).not.toBeNull();

    session.selection.setRange({ row: 0, col: 1 }, { row: 3, col: 1 });
    expect(session.tables.canEditActiveColumns()).toBe(true);
    expect(session.tables.insertColumnsLeft()).toBe(true);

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

    expect(session.tables.deleteColumns()).toBe(true);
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

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getTable(table!.id)?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 3, col: 3 },
    });
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("Column2");

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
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

    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 1 });
    const table = session.tables.createFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();
    expect(session.tables.setStyleOptions(table!.id, { showHeaderRow: false })).not.toBeNull();

    session.selection.setActiveCell({ row: 0, col: 1 });
    expect(session.tables.canEditActiveColumns()).toBe(false);
    expect(session.tables.insertColumnsLeft()).toBe(false);

    session.selection.setActiveCell({ row: 1, col: 1 });
    expect(session.tables.canEditActiveColumns()).toBe(true);
    expect(session.tables.insertColumnsLeft()).toBe(true);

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

    session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 1 });
    const table = session.tables.createFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();

    const result = session.tables.removeDuplicates(table!.id, [0, 1]);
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

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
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

    session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 2 });
    const table = session.tables.createFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();

    const result = session.tables.sortByColumns(table!.id, [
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

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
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

    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 3 });
    const table = session.tables.createFromSelection({ name: "SalesData" });
    expect(table).not.toBeNull();

    session.selection.setActiveCell({ row: 1, col: 3 });
    session.editor.startEditing("=[@Qty]*[@Price]");
    session.editor.commitEdit();

    expect(engine.getTable(table!.id)?.columns[3]?.calculatedFormula).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 1, 3)?.input).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 2, 3)?.input).toBe("=[@Qty]*[@Price]");
    expect(cellValue(engine, session, 1, 3)).toBe(10);
    expect(cellValue(engine, session, 2, 3)).toBe(21);

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getTable(table!.id)?.columns[3]?.calculatedFormula).toBeUndefined();
    expect(engine.getCellData(sheetId, 1, 3)).toBeUndefined();
    expect(engine.getCellData(sheetId, 2, 3)).toBeUndefined();

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(engine.getTable(table!.id)?.columns[3]?.calculatedFormula).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 1, 3)?.input).toBe("=[@Qty]*[@Price]");
    expect(engine.getCellData(sheetId, 2, 3)?.input).toBe("=[@Qty]*[@Price]");

    session.selection.setRange({ row: 2, col: 3 }, { row: 2, col: 3 });
    session.toolbar.clearSelection();
    expect(engine.getTable(table!.id)?.columns[3]?.calculatedFormulaOverrides).toEqual({
      2: true,
    });
    expect(engine.getCellData(sheetId, 2, 3)?.input).toBe("");

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getTable(table!.id)?.columns[3]?.calculatedFormulaOverrides).toBeUndefined();
    expect(engine.getCellData(sheetId, 2, 3)?.input).toBe("=[@Qty]*[@Price]");

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(engine.getTable(table!.id)?.columns[3]?.calculatedFormulaOverrides).toEqual({
      2: true,
    });

    session.selection.setActiveCell({ row: 1, col: 0 });
    expect(session.tables.insertRowsBelow()).toBe(true);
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
    expect(session.goTo.getRecentTargets()).toEqual(["'Sales Q1'!B4"]);

    session.sheets.setActiveSheet(sheetId);
    session.selection.setRange({ row: 1, col: 1 }, { row: 2, col: 2 });
    expect(session.goTo.defineNamedRange("Block")).toBe(true);
    session.selection.setActiveCell({ row: 0, col: 0 });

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
    expect(session.goTo.getRecentTargets()).toEqual(["Block", "'Sales Q1'!B4"]);
  });

  it("leaves the current selection untouched when Go To cannot resolve a target", () => {
    session.selection.setRange({ row: 1, col: 1 }, { row: 2, col: 2 });

    expect(session.goTo.goTo("A999")).toEqual({ ok: false, code: "invalidReference" });
    expect(session.getState().selection).toEqual({
      activeCell: { row: 1, col: 1 },
      ranges: [{
        start: { row: 1, col: 1 },
        end: { row: 2, col: 2 },
      }],
    });
    expect(session.goTo.getRecentTargets()).toEqual([]);
  });

  it("selects the next Find match from the active cell without updating Go To recents", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "needle");
    engine.setCellInput(sheetId, 0, 2, "needle");
    engine.setCellInput(sheetId, 2, 0, "needle");
    session.selection.setActiveCell({ row: 0, col: 0 });

    expect(session.find.findNext({ query: "needle" })).toMatchObject({
      ok: true,
      match: { sheetId, address: "C1" },
    });
    expect(session.getState().selection).toEqual({
      activeCell: { row: 0, col: 2 },
      ranges: [{ start: { row: 0, col: 2 }, end: { row: 0, col: 2 } }],
    });

    session.selection.setActiveCell({ row: 0, col: 0 });
    expect(session.find.findNext({ query: "needle", searchBy: "columns" })).toMatchObject({
      ok: true,
      match: { sheetId, address: "A3" },
    });
    expect(session.getState().selection.activeCell).toEqual({ row: 2, col: 0 });
    expect(session.goTo.getRecentTargets()).toEqual([]);
  });

  it("selects Find All matches without updating Go To recents", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "needle");
    engine.setCellInput(sheetId, 0, 2, "needle");
    session.selection.setActiveCell({ row: 0, col: 0 });

    const [match] = session.find.findAll({ query: "needle" });
    expect(match).toMatchObject({ sheetId, address: "A1" });
    expect(session.find.selectMatch(match!)).toBe(true);

    expect(session.getState().selection).toEqual({
      activeCell: { row: 0, col: 0 },
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
    });
    expect(session.goTo.getRecentTargets()).toEqual([]);
  });

  it("replaces the next match in cell contents and records undo", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "=A1+1");
    session.selection.setActiveCell({ row: 0, col: 1 });

    expect(session.find.replaceNext({ query: "A1", replacement: "B1" })).toMatchObject({
      ok: true,
      match: { sheetId, address: "C1" },
      replacementCount: 1,
    });
    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("=B1+1");
    expect(cellValue(engine, session, 0, 2)).toBe(3);
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 2 });
    expect(session.goTo.getRecentTargets()).toEqual([]);

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });

    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("=A1+1");
    expect(cellValue(engine, session, 0, 2)).toBe(2);
  });

  it("replaces a selected Find match instead of skipping to the following match", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "old");
    engine.setCellInput(sheetId, 0, 1, "old");
    session.selection.setActiveCell({ row: 0, col: 0 });

    const result = session.find.findNext({ query: "old" });
    expect(result).toMatchObject({
      ok: true,
      match: { sheetId, address: "B1" },
    });
    if (!result.ok) throw new Error("Expected Find Next to select B1");

    expect(session.find.replaceMatch(result.match, { query: "old", replacement: "new" })).toMatchObject({
      ok: true,
      match: { sheetId, address: "B1" },
      replacementCount: 1,
    });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("old");
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("new");
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 1 });

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });

    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("old");
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("old");
  });

  it("replaces all occurrences as one undoable edit", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "old old");
    engine.setCellInput(sheetId, 0, 1, "old");
    engine.setCellInput(sheetId, 0, 2, "keep");

    expect(session.find.replaceAll({ query: "old", replacement: "new" })).toEqual({
      ok: true,
      replacementCount: 3,
    });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("new new");
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("new");
    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("keep");

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });

    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("old old");
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("old");
    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("keep");
  });

  it("preserves whitespace-only replacements and clears exact-empty replacements", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "old");
    expect(session.find.replaceAll({ query: "old", replacement: "   " })).toEqual({
      ok: true,
      replacementCount: 1,
    });
    expect(engine.getCellData(sheetId, 0, 0)).toMatchObject({
      input: "   ",
      value: "   ",
      source: { kind: "text" },
    });

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("old");

    expect(session.find.replaceAll({ query: "old", replacement: "" })).toEqual({
      ok: true,
      replacementCount: 1,
    });
    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
  });

  it("replaces workbook matches across sheets as one undoable edit", () => {
    const firstSheetId = activeSheetId(session);
    const secondSheetId = engine.addSheet();

    engine.setCellInput(firstSheetId, 0, 0, "old");
    engine.setCellInput(firstSheetId, 0, 1, "old");
    engine.setCellInput(secondSheetId, 0, 0, "old");
    session.sheets.setActiveSheet(firstSheetId);

    expect(session.find.replaceAll({ query: "old", replacement: "new", within: "workbook" })).toEqual({
      ok: true,
      replacementCount: 3,
    });
    expect(engine.getCellData(firstSheetId, 0, 0)?.input).toBe("new");
    expect(engine.getCellData(firstSheetId, 0, 1)?.input).toBe("new");
    expect(engine.getCellData(secondSheetId, 0, 0)?.input).toBe("new");

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });

    expect(engine.getCellData(firstSheetId, 0, 0)?.input).toBe("old");
    expect(engine.getCellData(firstSheetId, 0, 1)?.input).toBe("old");
    expect(engine.getCellData(secondSheetId, 0, 0)?.input).toBe("old");
  });

  it("honors match case and whole-cell options when replacing", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "old");
    engine.setCellInput(sheetId, 0, 1, "Old");
    engine.setCellInput(sheetId, 0, 2, "older");

    expect(session.find.replaceAll({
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

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });

    expect(session.find.replaceAll({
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

    expect(session.find.replaceAll({ query: "*", replacement: "x" })).toEqual({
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
    expect(session.find.replaceAll({ query: "5", replacement: "6" })).toEqual({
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

    expect(session.find.findAll({ query: "SUM" })).toMatchObject([
      { sheetId, address: "C1", text: "=SUM(A1:B1)" },
    ]);
    expect(session.find.findAll({ query: "5", lookIn: "values" })).toMatchObject([
      { sheetId, address: "C1", text: "5" },
    ]);
    expect(session.find.findAll({ query: "SUM", lookIn: "values" })).toEqual([]);
  });

  it("finds across the workbook and leaves selection untouched when there is no match", () => {
    const firstSheetId = activeSheetId(session);
    const secondSheetId = engine.addSheet();
    engine.setCellInput(firstSheetId, 2, 0, "needle");
    engine.setCellInput(secondSheetId, 0, 1, "needle");

    session.sheets.setActiveSheet(firstSheetId);
    session.selection.setActiveCell({ row: 2, col: 0 });

    expect(session.find.findNext({ query: "needle", within: "workbook" })).toMatchObject({
      ok: true,
      match: { sheetId: secondSheetId, address: "B1" },
    });
    expect(session.getState().activeSheetId).toBe(secondSheetId);
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 1 });

    expect(session.find.findNext({ query: "missing", within: "workbook" })).toEqual({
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

    session.selection.setActiveCell({ row: 1, col: 1 });
    expect(session.goTo.goToSpecial("currentRegion")).toMatchObject({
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

    expect(session.goTo.goToSpecial("lastCell")).toMatchObject({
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
    expect(session.goTo.getRecentTargets()).toEqual(["D7", "A1:B2"]);
  });

  it("falls back to the active cell for empty current regions", () => {
    session.selection.setActiveCell({ row: 2, col: 2 });

    expect(session.goTo.goToSpecial("currentRegion")).toMatchObject({
      ok: true,
      target: {
        label: "C3",
        range: {
          start: { row: 2, col: 2 },
          end: { row: 2, col: 2 },
        },
      },
    });
    expect(session.goTo.goToSpecial("lastCell")).toEqual({ ok: false, code: "noUsedCell" });
    expect(session.getState().selection.activeCell).toEqual({ row: 2, col: 2 });
    expect(session.goTo.getRecentTargets()).toEqual(["C3"]);
  });

  it("goes to special cell predicates within the selected range", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "=A1+5");
    engine.setCellInput(sheetId, 0, 2, "=UNKNOWN()");
    engine.setCellInput(sheetId, 1, 1, "text");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 2 });

    expect(session.goTo.goToSpecial("blanks")).toMatchObject({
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
    expect(session.goTo.getRecentTargets()).toEqual([]);
  });

  it("uses the used range for special predicates when only one cell is selected", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "=A1+5");
    engine.setCellInput(sheetId, 4, 4, "Local");
    engine.setCellInput(sheetId, 4, 5, "Region");
    session.selection.setActiveCell({ row: 4, col: 4 });

    expect(session.goTo.goToSpecial("formulas")).toMatchObject({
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
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 3 });

    expect(session.goTo.goToSpecial("constants", { valueTypes: ["text"] })).toMatchObject({
      ok: true,
      target: {
        kind: "special",
        ranges: [
          { start: { row: 0, col: 1 }, end: { row: 0, col: 1 } },
        ],
      },
    });

    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 3 });
    expect(session.goTo.goToSpecial("formulas", { valueTypes: ["errors"] })).toMatchObject({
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
    session.selection.setActiveCell({ row: 0, col: 0 });

    expect(session.goTo.goToSpecial("visibleCellsOnly")).toMatchObject({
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

  it("goes to coalesced data-validation ranges within the current search scope", () => {
    const sheetId = activeSheetId(session);

    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [
        { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
        { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
      ],
      values: ["North", "South"],
    })).not.toBeNull();
    expect(engine.addBooleanDataValidationRule(sheetId, {
      ranges: [{ start: { row: 1, col: 4 }, end: { row: 2, col: 4 } }],
    })).not.toBeNull();
    session.selection.setActiveCell({ row: 0, col: 0 });

    expect(session.goTo.goToSpecial("dataValidation")).toMatchObject({
      ok: true,
      target: {
        kind: "special",
        label: "Data validation",
        ranges: [
          { start: { row: 1, col: 1 }, end: { row: 2, col: 2 } },
          { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
        ],
      },
    });
    expect(session.getState().selection).toEqual({
      activeCell: { row: 1, col: 1 },
      ranges: [
        { start: { row: 1, col: 1 }, end: { row: 2, col: 2 } },
        { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
      ],
    });
  });

  it("preserves selection when Go To Special finds no data-validation coverage", () => {
    session.selection.setRange({ row: 3, col: 2 }, { row: 5, col: 4 });

    expect(session.goTo.goToSpecial("dataValidation")).toEqual({
      ok: false,
      code: "noMatchingCells",
    });
    expect(session.getState().selection).toEqual({
      activeCell: { row: 3, col: 2 },
      ranges: [{ start: { row: 3, col: 2 }, end: { row: 5, col: 4 } }],
    });
  });

  it("leaves the current selection untouched when special predicates find no matches", () => {
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "10");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });

    expect(session.goTo.goToSpecial("errors")).toEqual({ ok: false, code: "noMatchingCells" });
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
    expect(session.goTo.defineNamedRange("Block")).toBe(true);
    expect(session.selection.getModel()).toMatchObject({
      activeCell: { row: 1, col: 1 },
      activeCellLabel: "B2",
      bounds: {
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 2, col: 2 },
      },
      focusCell: { row: 1, col: 1 },
      hasSingleRange: true,
      label: "B2:C3",
      nameBoxLabel: "Block",
    });

    engine.setCellInput(sheetId, 0, 0, "hello");
    session.selection.setActiveCell({ row: 0, col: 0 });
    expect(session.editor.getFormulaBarDisplayValue()).toBe("hello");

    session.editor.startEditing("draft");
    expect(session.editor.getFormulaBarDisplayValue()).toBe("draft");
  });

  it("shows worksheet-scoped names in the active worksheet name box", () => {
    const sheetId = activeSheetId(session);
    expect(engine.defineNamedRange("LocalCell", {
      sheetId,
      start: { row: 2, col: 2 },
      scope: { kind: "worksheet", sheetId },
    })).toBe(true);

    session.selection.setActiveCell({ row: 2, col: 2 });

    expect(session.selection.getNameBoxLabel()).toBe("LocalCell");
    expect(session.selection.getModel().nameBoxLabel).toBe("LocalCell");
  });

  it("serves the formula bar argument separator from the spreadsheet dialect", () => {
    const localized = createHarness("fr-FR").session;

    expect(createHarness("en-US").session.editor.getFormulaArgumentSeparator()).toBe(",");
    expect(localized.editor.getFormulaArgumentSeparator()).toBe(";");
  });

  it("tabs between cells when not editing", () => {
    session.selection.tab();
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 1 });

    session.selection.tab(true);
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 0 });
  });

  it("skips hidden columns while navigating and keeps whole-row selections anchored to visible cells", () => {
    session.selection.setRange({ row: 0, col: 0 }, { row: 19, col: 1 });
    expect(session.structural.hideColumns()).toBe(true);

    session.selection.setActiveCell({ row: 0, col: 0 });
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 2 });
    session.selection.navigate("right");
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 3 });

    session.selection.setRange({ row: 4, col: 0 }, { row: 4, col: 9 });
    expect(session.getState().selection.activeCell).toEqual({ row: 4, col: 2 });
  });

  it("hides selected rows, keeps a visible row selected, and can show adjacent hidden rows again", () => {
    const sheetId = activeSheetId(session);
    session.selection.setRange({ row: 2, col: 0 }, { row: 2, col: 9 });

    expect(session.structural.hideRows()).toBe(true);
    expect(engine.getState().sheets[sheetId].hiddenRows?.[2]).toBe(true);
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 3, col: 0 },
      end: { row: 3, col: 9 },
    });

    expect(session.structural.showHiddenRows()).toBe(true);
    expect(engine.getState().sheets[sheetId].hiddenRows?.[2]).toBeUndefined();
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 3, col: 0 },
      end: { row: 3, col: 9 },
    });
  });

  it("derives grid context menu sections from session state", () => {
    const sheetId = activeSheetId(session);

    session.selection.setRange({ row: 2, col: 0 }, { row: 2, col: 9 });
    const rowContextMenuModel = session.gridContextMenu.getModel("row");
    expect(rowContextMenuModel.sections.map((section) => section.kind)).toEqual([
      "clipboard",
      "clear",
      "rowVisibility",
      "rowOutline",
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
              { kind: "pasteSpecialMode", mode: "validation", enabled: false },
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
    const rowContextMenuModelWithHiddenNeighbor = session.gridContextMenu.getModel("row");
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

    session.selection.setRange({ row: 0, col: 2 }, { row: 19, col: 2 });
    const columnContextMenuModel = session.gridContextMenu.getModel("column");
    expect(columnContextMenuModel.sections.map((section) => section.kind)).toEqual([
      "clipboard",
      "clear",
      "columnVisibility",
      "columnOutline",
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
              { kind: "pasteSpecialMode", mode: "validation", enabled: false },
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
    const columnContextMenuModelWithHiddenNeighbor = session.gridContextMenu.getModel("column");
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

    session.clipboard.copy();
    const cellContextMenuModel = session.gridContextMenu.getModel("cell");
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
              { kind: "pasteSpecialMode", mode: "validation", enabled: true },
              { kind: "pasteSpecialMode", mode: "column-width", enabled: true },
            ],
          },
        ],
      });
  });

  it("derives Insert Clipboard Cells availability from copy or valid cut provenance", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);
    expect(engine.setCellInput(sheetId, 0, 0, "source")).toEqual({ ok: true });
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.cut();
    const validCut = session.clipboard.getPayload();
    if (!validCut) throw new Error("Expected a cut payload.");
    const insertItem = () => session.gridContextMenu.getModel("cell").sections
      .find((section) => section.kind === "clipboard")?.items
      .find((item) => item.kind === "insertClipboardCells");

    expect(canInsertClipboardCellsFromSessionState(engine, validCut)).toBe(true);
    expect(insertItem()).toMatchObject({ enabled: true });

    expect(canInsertClipboardCellsFromSessionState(engine, {
      ...validCut,
      clipboard: { ...validCut.clipboard, cutSource: undefined },
    })).toBe(false);
    const foreignEngine = new SpreadsheetEngine({ cols: 2, persistence: null, rows: 2 });
    expect(canInsertClipboardCellsFromSessionState(engine, {
      ...validCut,
      clipboard: {
        ...validCut.clipboard,
        cutSource: {
          runtimeIdentity: foreignEngine.getRuntimeIdentity(),
          runtimeRevision: engine.getRuntimeRevision(),
        },
      },
    })).toBe(false);
    expect(canInsertClipboardCellsFromSessionState(engine, {
      ...validCut,
      clipboard: {
        ...validCut.clipboard,
        sourceSheetId: "missing-sheet",
      },
    })).toBe(false);

    expect(engine.setCellInput(sheetId, 0, 0, "newer source")).toEqual({ ok: true });
    expect(canInsertClipboardCellsFromSessionState(engine, validCut)).toBe(false);
    expect(insertItem()).toMatchObject({ enabled: false });

    expect(canInsertClipboardCellsFromSessionState(engine, {
      clipboard: {
        ...validCut.clipboard,
        cutSource: undefined,
        sourceSheetId: "missing-sheet",
      },
      clipboardMode: "copy",
    })).toBe(true);
    session.clipboard.copy();
    expect(insertItem()).toMatchObject({ enabled: true });
  });

  it("executes grid context menu commands through the session model", () => {
    const sheetId = activeSheetId(session);

    session.editor.insertText("Alpha");
    session.editor.commitEdit();

    expect(session.gridContextMenu.getModel("cell").dispatchCommand({
      kind: "copy",
    })).toBe(true);
    expect(session.getState().clipboardMode).toBe("copy");
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    session.selection.setActiveCell({ row: 0, col: 1 });
    expect(session.gridContextMenu.getModel("cell").dispatchCommand({
      kind: "paste",
    })).toBe(true);
    expect(cellValue(engine, session, 0, 1)).toBe("Alpha");
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.gridContextMenu.getModel("cell").dispatchCommand({
      kind: "clearContent",
    })).toBe(true);
    expect(cellValue(engine, session, 0, 1)).toBeNull();

    session.selection.setRange({ row: 2, col: 0 }, { row: 2, col: 9 });
    expect(session.gridContextMenu.getModel("row").dispatchCommand({
      kind: "hideRows",
    })).toBe(true);
    expect(engine.getState().sheets[sheetId].hiddenRows?.[2]).toBe(true);
  });

  it("does not handle a context-menu clear rejected by validation", () => {
    const sheetId = activeSheetId(session);
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      values: ["North"],
      allowBlank: false,
    });
    engine.setCellInput(sheetId, 0, 0, "North");

    expect(session.gridContextMenu.getModel("cell").dispatchCommand({
      kind: "clearContent",
    })).toBe(false);
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("North");
    expect(session.getState().dataValidationFeedback).toMatchObject({
      kind: "error",
      coord: { row: 0, col: 0 },
    });
  });

  it("restores manual row visibility through undo and redo", () => {
    const sheetId = activeSheetId(session);
    session.selection.setRange({ row: 2, col: 0 }, { row: 2, col: 9 });

    expect(session.structural.hideRows()).toBe(true);
    expect(engine.getState().sheets[sheetId].hiddenRows?.[2]).toBe(true);

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getState().sheets[sheetId].hiddenRows?.[2]).toBeUndefined();

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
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

    session.selection.setActiveCell({ row: 2, col: 0 });
    expect(session.getState().selection.activeCell).toEqual({ row: 3, col: 0 });

    session.selection.setRange({ row: 3, col: 0 }, { row: 3, col: 9 });
    expect(session.structural.showHiddenRows()).toBe(false);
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

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getState().sheets[sheetId].filters).toBeUndefined();
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({});

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true });
  });

  it("creates and updates range filters from the current selection", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 1, 0, "Open");
    engine.setCellInput(sheetId, 2, 0, "Closed");
    engine.setCellInput(sheetId, 3, 0, "Open");

    session.selection.setActiveCell({ row: 1, col: 0 });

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

    expect(session.filters.applyRangeFilter(
      normalizeBounds({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      }),
      { 0: { type: "equals", value: "Open" } },
    )).toBe(true);

    const resolveDisplayText = (
      cell: DeepReadonly<CellData> | undefined,
    ) => cell?.input ?? "";
    expect(session.filters.getHeaderModel(resolveDisplayText)).toEqual({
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
    expect(session.filters.getHeaderModel()?.columns.map((column) => ({
      col: column.col,
      headerLabel: column.headerLabel,
    }))).toEqual([
      { col: 0, headerLabel: "Status" },
      { col: 1, headerLabel: "Amount" },
    ]);

    const statusModel = session.filters.getHeaderMenuModel(0, resolveDisplayText, "(Blanks)");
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

    expect(session.filters.getHeaderMenuModel(1, resolveDisplayText, "(Blanks)")?.columnValueType)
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

    const resolveDisplayText = (
      cell: DeepReadonly<CellData> | undefined,
    ) => cell?.input ?? "";
    const [model] = session.filters.getHeaderModels(resolveDisplayText);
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

    expect(session.filters.sortFilterTargetByColumn(target, 0, "asc")).toBe(true);
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Closed");
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Open");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Pending");
    expect(engine.getTable(table!.id)?.filter?.sort).toEqual({
      kind: "value",
      col: 0,
      order: "asc",
    });

    const resolveDisplayText = (
      cell: DeepReadonly<CellData> | undefined,
    ) => cell?.input ?? "";
    const headerModel = session.filters.getHeaderModels(resolveDisplayText)[0];
    expect(headerModel?.columns[0]).toMatchObject({
      col: 0,
      sorted: true,
      sort: {
        kind: "value",
        col: 0,
        order: "asc",
      },
    });
    expect(session.filters.getTargetHeaderMenuModel(
      target,
      0,
      resolveDisplayText,
    )?.activeSort).toEqual({
      kind: "value",
      col: 0,
      order: "asc",
    });

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Pending");
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Open");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Closed");
    expect(engine.getTable(table!.id)?.filter?.sort).toBeUndefined();

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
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

    expect(session.filters.applyRangeFilter(
      normalizeBounds({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 0 },
      }),
      {},
    )).toBe(true);

    const resolveDisplayText = (
      cell: DeepReadonly<CellData> | undefined,
    ) => cell?.input ?? "";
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

    expect(session.filters.applyRangeFilter(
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

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getState().sheets[sheetId].filters).toBeUndefined();
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({});

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 3: true });
  });

  it("applies compound text filters through session history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 1, 0, "P1");
    engine.setCellInput(sheetId, 2, 0, "P2");
    engine.setCellInput(sheetId, 3, 0, "Q1");
    engine.setCellInput(sheetId, 4, 0, "R3");

    expect(session.filters.applyRangeFilter(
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

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getState().sheets[sheetId].filters).toBeUndefined();
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({});

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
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

    expect(session.filters.applyRangeFilter(
      normalizeBounds({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      }),
      {},
    )).toBe(true);
    expect(session.filters.sortRangeByColor(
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

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Pending");
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Open");
    expect(engine.getCellData(sheetId, 2, 0)?.format?.bgColor).toBe("#34A853");
    expect(engine.getState().sheets[sheetId].filters?.sort).toBeUndefined();

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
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

    expect(session.filters.applyRangeFilter(
      normalizeBounds({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      }),
      {},
    )).toBe(true);
    expect(session.filters.sortRangeByColumn(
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

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Pending");
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Open");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Closed");

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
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

    expect(session.filters.applyRangeFilter(
      normalizeBounds({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 0 },
      }),
      { 0: { type: "equals", value: "Closed" } },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 1: true, 3: true });

    expect(session.filters.clearRangeFilters()).toBe(true);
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

    expect(session.filters.applyRangeFilter(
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
    session.selection.enterFromGrid();
    expect(session.getState().editingCell).toEqual({ row: 0, col: 0 });

    session.editor.setEditValue("42");
    session.editor.commitEditAndMove(1, 0);

    expect(cellValue(engine, session, 0, 0)).toBe(42);
    expect(session.getState().selection.activeCell).toEqual({ row: 1, col: 0 });
  });

  it("clears the selected range through the semantic session API", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "20");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });

    session.toolbar.clearSelection();

    expect(cellValue(engine, session, 0, 0)).toBeNull();
    expect(cellValue(engine, session, 0, 1)).toBeNull();
    expect(session.getState().undoStack.slice(-1)[0]?.kind).toBe("cellRange");

    session.undo();
    expect(cellValue(engine, session, 0, 0)).toBe(10);
    expect(cellValue(engine, session, 0, 1)).toBe(20);

    session.redo();
    expect(cellValue(engine, session, 0, 0)).toBeNull();
    expect(cellValue(engine, session, 0, 1)).toBeNull();
  });

  it("double-click editing targets the clicked cell", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 1, 1, "hello");

    session.editor.doubleClickCell({ row: 1, col: 1 });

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

    session.selection.setRange({ row: 1, col: 0 }, { row: 1, col: 9 });

    expect(session.structural.insertRowsAbove()).toBe(true);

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

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("=SUM(A1:A2)");
    expect(engine.getNamedRange("Input")).toMatchObject({
      end: { row: 1, col: 0 },
    });
  });

  it("undoes and redoes safe PivotTable structural moves without recording rejections", () => {
    const sheetId = activeSheetId(session);
    [
      ["Region", "Sales"],
      ["North", "10"],
      ["South", "20"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sheetId, rowIndex, colIndex, value);
      });
    });
    const pivotSourceId = "session-pivot-source";
    const regionId = `${pivotSourceId}:field:1`;
    const salesId = `${pivotSourceId}:field:2`;
    engine.addPivotSource(createPivotRangeSource({
      id: pivotSourceId,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
    }));
    const definition: PivotDefinition = {
      rowFieldIds: [regionId],
      columnFieldIds: [],
      filters: [],
      measures: [{
        id: "session-sales-sum",
        sourceFieldId: salesId,
        caption: "Sum of Sales",
        summarizeBy: "sum",
      }],
    };
    const created = engine.createPivotTable({
      sourceId: pivotSourceId,
      sheetId,
      anchor: { row: 6, col: 0 },
      definition,
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(engine.getCellData(sheetId, 6, 0)?.value).toBe("Region");
    expect(session.grid.getEffectiveCellData(6, 0)?.value).toBe("Region");
    expect(session.grid.getCellReadModel(6, 0).cell?.value).toBe("Region");
    const pivotReadModels = session.grid.getCellReadModels({
      topLeft: { row: 6, col: 0 },
      bottomRight: { row: 9, col: 1 },
    });
    expect(pivotReadModels).toHaveLength(8);
    expect(pivotReadModels.every((model) => model.cell !== undefined)).toBe(true);

    session.selection.setActiveCell({ row: 0, col: 0 });
    expect(session.structural.insertRowsAbove()).toBe(true);
    expect(engine.getPivotTable(created.pivotTable.id)?.anchor).toEqual({ row: 7, col: 0 });
    expect(engine.getPivotSource(pivotSourceId)).toMatchObject({
      range: {
        start: { row: 1, col: 0 },
        end: { row: 3, col: 1 },
      },
    });
    expect(engine.getCellData(sheetId, 7, 0)?.value).toBe("Region");

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getPivotTable(created.pivotTable.id)?.anchor).toEqual({ row: 6, col: 0 });
    expect(engine.getPivotSource(pivotSourceId)).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
    });
    expect(engine.getCellData(sheetId, 6, 0)?.value).toBe("Region");

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(engine.getPivotTable(created.pivotTable.id)?.anchor).toEqual({ row: 7, col: 0 });
    expect(engine.getCellData(sheetId, 7, 0)?.value).toBe("Region");

    const undoDepth = session.getState().undoStack.length;
    session.selection.setActiveCell({ row: 8, col: 0 });
    expect(session.structural.insertRowsAbove()).toBe(false);
    expect(session.getState().undoStack).toHaveLength(undoDepth);
    expect(engine.getPivotTable(created.pivotTable.id)?.anchor).toEqual({ row: 7, col: 0 });
    expect(engine.getCellData(sheetId, 8, 0)?.value).toBe("North");
  });

  it("deletes rows and rewrites cross-sheet references", () => {
    const sheet1Id = activeSheetId(session);
    engine.setCellInput(sheet1Id, 0, 0, "10");
    engine.setCellInput(sheet1Id, 1, 0, "20");

    session.sheets.addSheet();
    const sheet2Id = activeSheetId(session);
    engine.setCellInput(sheet2Id, 0, 0, "=Sheet1!A2");
    engine.setCellInput(sheet2Id, 1, 0, "=SUM(Sheet1!A1:A2)");

    session.sheets.setActiveSheet(sheet1Id);
    session.selection.setActiveCell({ row: 1, col: 0 });

    expect(session.structural.deleteRows()).toBe(true);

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

    session.selection.setRange({ row: 0, col: 1 }, { row: 19, col: 1 });

    expect(session.structural.insertColumnsLeft()).toBe(true);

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

    session.selection.setActiveCell({ row: 0, col: 1 });

    expect(session.structural.deleteColumns()).toBe(true);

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

    localizedSession.editor.doubleClickCell({ row: 1, col: 1 });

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

    localizedSession.editor.doubleClickCell({ row: 1, col: 1 });

    expect(localizedSession.getState().editingCell).toEqual({ row: 1, col: 1 });
    expect(localizedSession.getState().editValue).toBe("1/2/2024");
  });

  it("navigates through spill children without snapping back to the anchor", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.setCellInput(sheetId, 2, 0, "3");
    engine.setCellInput(sheetId, 0, 3, "=FILTER(A1:A3,A1:A3>0)");

    session.selection.setActiveCell({ row: 1, col: 3 });
    expect(session.getState().selection.activeCell).toEqual({ row: 1, col: 3 });

    session.selection.navigate("down");
    expect(session.getState().selection.activeCell).toEqual({ row: 2, col: 3 });

    session.selection.navigate("down");
    expect(session.getState().selection.activeCell).toEqual({ row: 3, col: 3 });
  });

  it("toggles text formatting through semantic commands", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "text");
    session.selection.setActiveCell({ row: 0, col: 0 });

    session.toolbar.toggleFormat("bold");
    session.toolbar.toggleFormat("italic");
    session.toolbar.toggleFormat("underline");
    session.toolbar.toggleFormat("strikethrough");

    let cell = engine.getCellData(sheetId, 0, 0);
    expect(cell?.format).toMatchObject({
      bold: true,
      italic: true,
      underline: true,
      strikethrough: true,
    });

    session.toolbar.toggleFormat("bold");
    session.toolbar.toggleFormat("strikethrough");
    cell = engine.getCellData(sheetId, 0, 0);
    expect(cell?.format?.bold).toBe(false);
    expect(cell?.format?.strikethrough).toBe(false);
  });

  it("applies wrap formatting across the current selection", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "hello");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });

    session.toolbar.formatSelectedCells({ wrapStyle: "wrap" });

    expect(engine.getCellData(sheetId, 0, 0)?.format?.wrapStyle).toBe("wrap");
  });

  it("applies and clears font family formatting across the current selection", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "hello");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });

    session.toolbar.formatSelectedCells({ fontFamily: "Georgia, serif" });
    expect(engine.getCellData(sheetId, 0, 0)?.format?.fontFamily).toBe("Georgia, serif");

    session.toolbar.formatSelectedCells({ fontFamily: undefined });
    expect(engine.getCellData(sheetId, 0, 0)?.format?.fontFamily).toBeUndefined();
  });

  it("applies and clears font size formatting across the current selection", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "hello");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });

    session.toolbar.formatSelectedCells({ fontSize: 18 });
    expect(engine.getCellData(sheetId, 0, 0)?.format?.fontSize).toBe(18);

    session.toolbar.formatSelectedCells({ fontSize: undefined });
    expect(engine.getCellData(sheetId, 0, 0)?.format?.fontSize).toBeUndefined();
  });

  it("clears every format field, borders, and conditional formats while preserving the cell bundle", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "1000.12");
    engine.setCellHyperlink(sheetId, 0, 0, {
      kind: "external",
      target: "https://example.com/source",
    });
    const commentThread = {
      persons: [{
        id: "11111111-1111-4111-8111-111111111111",
        displayName: "Ada",
      }],
      comments: [{
        id: "22222222-2222-4222-8222-222222222222",
        personId: "11111111-1111-4111-8111-111111111111",
        createdAt: "2026-08-22T00:00:00.000Z",
        text: "Keep this thread.",
      }],
    };
    expect(engine.writeCells([{
      kind: "input",
      sheetId,
      row: 0,
      col: 0,
      input: "1000.12",
      note: { author: "Ada", text: "Keep this note." },
      commentThread,
    }])).toEqual({ ok: true });
    expect(engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 0, col: 1 },
    })).toMatchObject({ ok: true, changed: true });
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });

    const format: Required<CellFormat> = {
      bold: true,
      italic: true,
      underline: true,
      strikethrough: true,
      fontFamily: "Inter",
      fontSize: 14,
      textColor: "#112233",
      bgColor: "#ddeeff",
      align: "center",
      verticalAlign: "middle",
      wrapStyle: "wrap",
      indent: 2,
      displayFormat: "0.00E+00",
      displayFormatSource: "auto",
      locked: false,
      hiddenFormula: true,
      dataBar: {
        color: "#336699",
        ratio: 0.75,
        axisRatio: 0.25,
        axisColor: "#000000",
        direction: "positive",
        showValue: false,
      },
      iconSet: { iconSet: "3Arrows", iconIndex: 2, showValue: false },
    };
    session.toolbar.formatSelectedCells(format);
    session.toolbar.applyBorderPreset("all");
    expect(session.conditionalFormats.addGreaterThanRule(500, { textColor: "#0b8043" })).toBe(true);
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 1 } }],
      values: ["1000.12"],
      allowBlank: false,
    })).not.toBeNull();
    expect(engine.getCellData(sheetId, 0, 0)?.format).toEqual(format);

    const before = engine.createDocumentSnapshot();
    const beforeCell = engine.createCellSnapshot(sheetId, 0, 0)!;
    const beforeValidation = engine.createDocumentSnapshot()
      .sheets[sheetId].dataValidationRules;
    const beforeMerges = engine.createDocumentSnapshot().sheets[sheetId].merges;
    const historyLength = session.getState().undoStack.length;

    session.toolbar.clearSelectedFormatting();

    const afterCell = engine.getCellData(sheetId, 0, 0)!;
    const { format: beforeFormat, ...beforePreservedCell } = beforeCell;
    const { format: afterFormat, ...afterPreservedCell } = afterCell;
    expect(beforeFormat).toEqual(format);
    expect(afterFormat).toBeUndefined();
    expect(afterPreservedCell).toEqual(beforePreservedCell);
    expect(borderStyle(engine, session, 0, 0, "top")).toBeUndefined();
    expect(borderStyle(engine, session, 0, 0, "right")).toBeUndefined();
    expect(engine.getState().sheets[sheetId].conditionalFormats ?? []).toEqual([]);
    expect(engine.getState().sheets[sheetId].dataValidationRules).toEqual(beforeValidation);
    expect(engine.getState().sheets[sheetId].merges).toEqual(beforeMerges);
    expect(session.getState().undoStack).toHaveLength(historyLength + 1);
    expect(session.getState().undoStack[historyLength]?.kind).toBe("snapshot");
    const after = engine.createDocumentSnapshot();

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });

    expect(engine.createDocumentSnapshot()).toEqual(before);

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });

    expect(engine.createDocumentSnapshot()).toEqual(after);
  });

  it("clears the complete selected bundle and restores it exactly through undo and redo", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "1000.12");
    engine.setCellHyperlink(sheetId, 0, 0, {
      kind: "external",
      target: "https://example.com/source",
    });
    const commentThread = {
      persons: [{
        id: "11111111-1111-4111-8111-111111111111",
        displayName: "Ada",
      }],
      comments: [{
        id: "22222222-2222-4222-8222-222222222222",
        personId: "11111111-1111-4111-8111-111111111111",
        createdAt: "2026-08-22T00:00:00.000Z",
        text: "Review this cell.",
      }],
    };
    expect(engine.writeCells([{
      kind: "input",
      sheetId,
      row: 0,
      col: 0,
      input: "1000.12",
      note: { author: "Ada", text: "Keep the source." },
      commentThread,
    }])).toEqual({ ok: true });
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });

    session.toolbar.formatSelectedCells({ bold: true, bgColor: "#ff00ff" });
    session.toolbar.applyBorderPreset("all");
    expect(session.conditionalFormats.addGreaterThanRule(500, { textColor: "#0b8043" })).toBe(true);
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      values: ["1000.12"],
      allowBlank: false,
    })).not.toBeNull();
    const before = engine.createDocumentSnapshot();
    const runtimeRevision = engine.getRuntimeRevision();
    const historyLength = session.getState().undoStack.length;

    expect(session.toolbar.clearSelectedAll()).toEqual({ ok: true });

    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
    expect(borderStyle(engine, session, 0, 0, "top")).toBeUndefined();
    expect(engine.getState().sheets[sheetId].conditionalFormats ?? []).toEqual([]);
    expect(engine.getState().sheets[sheetId].dataValidationRules ?? []).toEqual([]);
    expect(engine.getRuntimeRevision()).toBe(runtimeRevision + 1);
    expect(session.getState().undoStack).toHaveLength(historyLength + 1);
    expect(session.getState().undoStack[historyLength]?.kind).toBe("snapshot");
    const after = engine.createDocumentSnapshot();

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });

    expect(engine.createDocumentSnapshot()).toEqual(before);

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });

    expect(engine.createDocumentSnapshot()).toEqual(after);
  });

  it("keeps formatting, borders, conditional formats, and validation on explicit clear content", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "North");
    engine.setCellHyperlink(sheetId, 0, 0, {
      kind: "external",
      target: "https://example.com/north",
    });
    const commentThread = {
      persons: [{
        id: "33333333-3333-4333-8333-333333333333",
        displayName: "Ada",
      }],
      comments: [{
        id: "44444444-4444-4444-8444-444444444444",
        personId: "33333333-3333-4333-8333-333333333333",
        createdAt: "2026-08-22T00:00:00.000Z",
        text: "Content annotation",
      }],
    };
    expect(engine.writeCells([{
      kind: "input",
      sheetId,
      row: 0,
      col: 0,
      input: "North",
      note: { author: "Ada", text: "North region" },
      commentThread,
    }])).toEqual({ ok: true });
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
    session.toolbar.formatSelectedCells({ bold: true, bgColor: "#ff00ff" });
    session.toolbar.applyBorderPreset("all");
    expect(session.conditionalFormats.addGreaterThanRule(0, {
      textColor: "#0b8043",
    })).toBe(true);
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      values: ["North"],
      allowBlank: true,
    })).not.toBeNull();
    const before = engine.createDocumentSnapshot();

    expect(session.toolbar.clearSelection()).toEqual({ ok: true });

    expect(engine.getCellData(sheetId, 0, 0)).toEqual({
      input: "",
      value: null,
      format: { bold: true, bgColor: "#ff00ff" },
    });
    expect(borderStyle(engine, session, 0, 0, "top")).toMatchObject({
      color: "#111827",
      width: 1,
    });
    expect(engine.getState().sheets[sheetId].conditionalFormats).toHaveLength(1);
    expect(engine.getState().sheets[sheetId].dataValidationRules).toHaveLength(1);
    expect(
      session.getState().undoStack[session.getState().undoStack.length - 1]?.kind,
    ).toBe("cellRange");
    const after = engine.createDocumentSnapshot();

    session.undo();
    expect(engine.createDocumentSnapshot()).toEqual(before);
    session.redo();
    expect(engine.createDocumentSnapshot()).toEqual(after);
  });

  it("applies border presets across the current selection", () => {
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });

    session.toolbar.applyBorderPreset("outer");

    expect(borderStyle(engine, session, 0, 0, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 0, "left")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 1, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 1, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 1, 0, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 1, 0, "left")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 1, 1, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 1, 1, "right")).toMatchObject({ color: "#111827", width: 1 });

    session.toolbar.applyBorderPreset("inner");

    expect(borderStyle(engine, session, 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 0, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 1, 1, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 1, 1, "left")).toMatchObject({ color: "#111827", width: 1 });
  });

  it("applies inner horizontal and vertical border presets independently", () => {
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });

    session.toolbar.applyBorderPreset("horizontal");

    expect(borderStyle(engine, session, 0, 0, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 1, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 1, 0, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 1, 1, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 0, "top")).toBeUndefined();
    expect(borderStyle(engine, session, 1, 1, "bottom")).toBeUndefined();

    session.toolbar.applyBorderPreset("vertical");

    expect(borderStyle(engine, session, 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 1, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 1, "left")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 1, 1, "left")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 0, "left")).toBeUndefined();
    expect(borderStyle(engine, session, 1, 1, "right")).toBeUndefined();
  });

  it("applies border presets independently across disjoint ranges", () => {
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
    session.selection.addRange({ row: 0, col: 2 });

    session.toolbar.applyBorderPreset("outer");

    expect(borderStyle(engine, session, 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 2, "left")).toMatchObject({ color: "#111827", width: 1 });
  });

  it("keeps border color and stroke as pending state for future applications", () => {
    session.toolbar.setNextBorderColor("#ff0000");
    session.toolbar.setNextBorderWidth(3);
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.toolbar.applyBorderPreset("all");

    expect(session.getState().nextBorderColor).toBe("#ff0000");
    expect(session.getState().nextBorderWidth).toBe(3);
    expect(session.getState().nextBorderLineStyle).toBe("solid");
    expect(borderStyle(engine, session, 0, 0, "top")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(borderStyle(engine, session, 0, 0, "right")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(borderStyle(engine, session, 0, 0, "bottom")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(borderStyle(engine, session, 0, 0, "left")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });

    session.selection.setActiveCell({ row: 0, col: 1 });
    session.toolbar.applyBorderPreset("left");

    expect(borderStyle(engine, session, 0, 1, "left")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(borderStyle(engine, session, 0, 0, "right")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
  });

  it("applies dashed border strokes from pending session state", () => {
    session.toolbar.setNextBorderColor("#ff0000");
    session.toolbar.setNextBorderLineStyle("dashed");
    session.selection.setActiveCell({ row: 0, col: 0 });

    session.toolbar.applyBorderPreset("all");

    expect(session.getState().nextBorderLineStyle).toBe("dashed");
    expect(borderStyle(engine, session, 0, 0, "top")).toMatchObject({ color: "#ff0000", width: 1, lineStyle: "dashed" });
    expect(borderStyle(engine, session, 0, 0, "right")).toMatchObject({ color: "#ff0000", width: 1, lineStyle: "dashed" });
    expect(borderStyle(engine, session, 0, 0, "bottom")).toMatchObject({ color: "#ff0000", width: 1, lineStyle: "dashed" });
    expect(borderStyle(engine, session, 0, 0, "left")).toMatchObject({ color: "#ff0000", width: 1, lineStyle: "dashed" });
  });

  it("keeps inner border styles when outside borders are restyled later", () => {
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
    session.toolbar.applyBorderPreset("all");
    session.toolbar.setNextBorderColor("#ff0000");
    session.toolbar.setNextBorderWidth(3);
    session.toolbar.applyBorderPreset("outer");

    expect(borderStyle(engine, session, 0, 0, "top")).toMatchObject({ color: "#ff0000", width: 3 });
    expect(borderStyle(engine, session, 0, 0, "left")).toMatchObject({ color: "#ff0000", width: 3 });
    expect(borderStyle(engine, session, 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 0, "bottom")).toMatchObject({ color: "#111827", width: 1 });
  });

  it("keeps shared seam contributions separate for each side", () => {
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.toolbar.applyBorderPreset("right");

    session.toolbar.setNextBorderColor("#ff0000");
    session.toolbar.setNextBorderWidth(3);
    session.selection.setActiveCell({ row: 0, col: 1 });
    session.toolbar.applyBorderPreset("left");

    expect(borderStyle(engine, session, 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 1, "left")).toMatchObject({ color: "#ff0000", width: 3 });
  });

  it("clears borders through history-aware border commands", () => {
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });

    session.toolbar.applyBorderPreset("all");
    expect(borderStyle(engine, session, 0, 0, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 0, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle(engine, session, 0, 0, "left")).toMatchObject({ color: "#111827", width: 1 });

    session.toolbar.applyBorderPreset("none");
    expect(borderStyle(engine, session, 0, 0, "top")).toBeUndefined();
    expect(borderStyle(engine, session, 0, 0, "right")).toBeUndefined();
    expect(borderStyle(engine, session, 0, 0, "bottom")).toBeUndefined();
    expect(borderStyle(engine, session, 0, 0, "left")).toBeUndefined();

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(borderStyle(engine, session, 0, 0, "top")).toMatchObject({ color: "#111827", width: 1 });
  });

  it("proxies history operations through the semantic session API", () => {
    session.editor.startEditing("hello");
    session.editor.commitEdit();
    expect(cellValue(engine, session, 0, 0)).toBe("hello");
    expect(session.getState().undoStack.slice(-1)[0]?.kind).toBe("cell");

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(cellValue(engine, session, 0, 0)).toBeNull();

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(cellValue(engine, session, 0, 0)).toBe("hello");
  });

  it("restores formula dependents through lightweight cell history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "2");
    engine.setCellInput(sheetId, 0, 1, "=A1*3");

    session.editor.startEditing("5");
    session.editor.commitEdit();
    expect(cellValue(engine, session, 0, 1)).toBe(15);
    expect(session.getState().undoStack.slice(-1)[0]?.kind).toBe("cell");

    session.undo();
    expect(cellValue(engine, session, 0, 0)).toBe(2);
    expect(cellValue(engine, session, 0, 1)).toBe(6);

    session.redo();
    expect(cellValue(engine, session, 0, 0)).toBe(5);
    expect(cellValue(engine, session, 0, 1)).toBe(15);
  });

  it("selects and edits the merge anchor when a covered cell is activated", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "merge");
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    });

    session.selection.setActiveCell({ row: 0, col: 1 });
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(session.getState().selection.ranges[0].end).toEqual({ row: 1, col: 1 });

    session.editor.startEditing();
    expect(session.getState().editingCell).toEqual({ row: 0, col: 0 });
    expect(session.getState().editValue).toBe("merge");
  });

  it("exposes merge-aware read model state for app selectors", () => {
    const sheetId = activeSheetId(session);
    const grid = session.grid;
    engine.setCellInput(sheetId, 0, 0, "merge");
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    });

    expect(grid.getStoredCellData(0, 0)?.input).toBe("merge");
    expect(grid.getEffectiveCellData(0, 1)?.input).toBe("merge");
    expect(grid.getCellMergeBounds(0, 1)).toEqual({
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    });
    expect(grid.getCellMergeState(0, 1)).toEqual({
      anchor: { row: 0, col: 0 },
      isAnchor: false,
      isCovered: true,
      rowSpan: 2,
      colSpan: 2,
    });
    expect(grid.getCellReadModel(0, 1)).toMatchObject({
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
    expect(grid.getCellReadModels({
      topLeft: { row: 0, col: 1 },
      bottomRight: { row: 0, col: 1 },
    })).toHaveLength(1);

    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
    expect(session.selection.getBounds()).toEqual({
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    });
    expect(session.selection.isCellSelected(0, 1)).toBe(true);
    expect(session.toolbar.canMergeSelection()).toBe(false);
    expect(session.toolbar.hasMergeInSelection()).toBe(true);

    expect(session.toolbar.hasBorderInSelection()).toBe(false);
    session.toolbar.applyBorderPreset("outer");
    expect(session.toolbar.hasBorderInSelection()).toBe(true);
  });

  it("reuses document cell reads when only the selection changes", () => {
    const sheetId = activeSheetId(session);
    const bounds = {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 2 },
    };
    engine.setCellInput(sheetId, 0, 0, "A");
    engine.setCellInput(sheetId, 0, 1, "B");

    const getCellData = vi.spyOn(engine, "getCellData");
    const getMergeInfo = vi.spyOn(engine, "getMergeInfo");
    const getPivotGeneratedCell = vi.spyOn(engine, "getPivotGeneratedCell");
    const initial = session.grid.getCellReadModels(bounds);
    expect(initial.find((model) => model.coord.row === 0 && model.coord.col === 0))
      .toMatchObject({ isActive: true, isSelected: true });

    session.selection.setActiveCell({ row: 0, col: 1 });
    getCellData.mockClear();
    getMergeInfo.mockClear();
    getPivotGeneratedCell.mockClear();

    const navigated = session.grid.getCellReadModels(bounds);
    expect(navigated.find((model) => model.coord.row === 0 && model.coord.col === 0))
      .toMatchObject({ isActive: false, isSelected: false });
    expect(navigated.find((model) => model.coord.row === 0 && model.coord.col === 1))
      .toMatchObject({ isActive: true, isSelected: true });
    expect(getCellData).not.toHaveBeenCalled();
    expect(getMergeInfo).not.toHaveBeenCalled();
    expect(getPivotGeneratedCell).not.toHaveBeenCalled();

    engine.setCellInput(sheetId, 0, 2, "C");
    getCellData.mockClear();
    getMergeInfo.mockClear();
    getPivotGeneratedCell.mockClear();

    const changed = session.grid.getCellReadModels(bounds);
    expect(changed.find((model) => model.coord.row === 0 && model.coord.col === 2)?.cell?.input)
      .toBe("C");
    expect(getCellData).toHaveBeenCalled();
    expect(getMergeInfo).toHaveBeenCalled();
    expect(getPivotGeneratedCell).toHaveBeenCalled();
  });

  it("navigates across merged bounds instead of entering covered cells", () => {
    const sheetId = activeSheetId(session);
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    });

    session.selection.setActiveCell({ row: 0, col: 0 });
    session.selection.navigate("right");
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 2 });

    session.selection.navigate("left");
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 0 });

    session.selection.navigate("down");
    expect(session.getState().selection.activeCell).toEqual({ row: 2, col: 0 });
  });

  it("shrinks a shift selection across merged cells by logical cell units", () => {
    const sheetId = activeSheetId(session);
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 1 },
      bottomRight: { row: 0, col: 3 },
    });

    session.selection.setActiveCell({ row: 0, col: 0 });

    session.selection.navigate("right", true);
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 0, col: 3 },
    });

    session.selection.navigate("left", true);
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

    session.selection.setActiveCell({ row: 0, col: 0 });

    session.selection.navigate("right", true);
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 2 },
    });

    session.selection.navigate("left", true);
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

    session.selection.setRange({ row: 0, col: 2 }, { row: rows - 1, col: 2 });
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 2 });
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 2 },
      end: { row: rows - 1, col: 2 },
    });

    session.selection.extend({ row: rows - 1, col: 4 });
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

    session.selection.setRange({ row: 2, col: 0 }, { row: 2, col: cols - 1 });
    expect(session.getState().selection.activeCell).toEqual({ row: 2, col: 0 });
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 2, col: 0 },
      end: { row: 2, col: cols - 1 },
    });

    session.selection.extend({ row: 4, col: cols - 1 });
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 2, col: 0 },
      end: { row: 4, col: cols - 1 },
    });
  });

  it("merges and splits selections through session history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "keep");
    engine.setCellInput(sheetId, 0, 1, "discard");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });

    expect(session.toolbar.mergeSelection()).toBe(true);
    expect(engine.getSheet(sheetId)?.merges[cellKey(0, 0)]).toBeDefined();
    expect(engine.getSheet(sheetId)?.cells[cellKey(0, 1)]).toBeUndefined();

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getSheet(sheetId)?.merges).toEqual({});
    expect(engine.getSheet(sheetId)?.cells[cellKey(0, 1)]?.input).toBe("discard");

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(engine.getSheet(sheetId)?.merges[cellKey(0, 0)]).toBeDefined();

    expect(session.toolbar.splitSelection()).toBe(true);
    expect(engine.getSheet(sheetId)?.merges).toEqual({});
    expect(engine.getSheet(sheetId)?.cells[cellKey(0, 0)]?.input).toBe("keep");
  });

  it("merges selections horizontally through session history while preserving the selection bounds", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "top");
    engine.setCellInput(sheetId, 1, 0, "bottom");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });

    expect(session.toolbar.mergeSelection("horizontal")).toBe(true);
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

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getSheet(sheetId)?.merges).toEqual({});

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(engine.getSheet(sheetId)?.merges[cellKey(1, 0)]).toBeDefined();
  });

  it("merges selections vertically through session history while preserving the selection bounds", () => {
    const sheetId = activeSheetId(session);
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });

    expect(session.toolbar.mergeSelection("vertical")).toBe(true);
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
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
    session.selection.addRange({ row: 2, col: 2 });

    expect(session.toolbar.mergeSelection()).toBe(false);
    expect(session.toolbar.splitSelection()).toBe(false);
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
    session.editor.startEditing("+");
    session.editor.insertFormulaRef({ row: 1, col: 1 });
    session.editor.finishFormulaRef();
    session.editor.commitEdit();

    expect(engine.getCellData(activeSheetId(session), 0, 0)?.input).toBe("=B2");
    expect(cellValue(engine, session, 0, 0)).toBe(42);
  });

  it("uses arrow navigation to insert and extend refs in formula mode", () => {
    session.selection.setActiveCell({ row: 3, col: 0 });
    session.editor.startEditing("=SUM(");

    session.selection.navigate("up");
    expect(session.getState().editValue).toBe("=SUM(A3");

    session.selection.navigate("up", true);
    expect(session.getState().editValue).toBe("=SUM(A3:A2");

    session.editor.finishFormulaRef();
    session.editor.setEditValue("=SUM(A3:A2)");
    session.editor.commitEdit();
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
    localizedSession.selection.setActiveCell({ row: 3, col: 1 });
    localizedSession.editor.startEditing("=SOMME(");

    localizedSession.selection.navigate("up");
    expect(localizedSession.getState().editValue).toBe("=SOMME(B3");

    localizedSession.editor.insertText(";");
    localizedSession.selection.navigate("left");
    expect(localizedSession.getState().editValue).toBe("=SOMME(B3;A4");

    localizedSession.editor.finishFormulaRef();
    localizedSession.editor.setEditValue("=SOMME(B3;A4)");
    localizedSession.editor.commitEdit();
    expect(localizedEngine.getCellData(sheetId, 3, 1)?.input).toBe("=SUM(B3,A4)");
    expect(unwrapCellValue(localizedEngine.getCellData(sheetId, 3, 1)?.value ?? null)).toBe(35);
  });

  it("supports building multi-reference formulas through successive session ref inserts", () => {
    session.editor.startEditing("=");

    session.editor.insertFormulaRef({ row: 1, col: 1 });
    session.editor.finishFormulaRef();
    session.editor.setEditValue("=B2+");
    session.editor.setEditorSelection(4);

    session.editor.insertFormulaRef({ row: 2, col: 0 });
    expect(session.getState().editValue).toBe("=B2+A3");

    session.editor.finishFormulaRef();
    session.editor.commitEdit();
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
    localizedSession.selection.setActiveCell({ row: 0, col: 2 });

    const initial = "=SI(A1>0;SOMME();0)";
    const insertPos = initial.indexOf(")");
    localizedSession.editor.startEditing(initial);
    localizedSession.editor.setEditorSelection(insertPos, insertPos);
    localizedSession.editor.insertFormulaRef({ row: 1, col: 1 });

    expect(localizedSession.getState().editValue).toBe("=SI(A1>0;SOMME(B2);0)");

    localizedSession.editor.finishFormulaRef();
    localizedSession.editor.commitEdit();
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
    localizedSession.selection.setActiveCell({ row: 0, col: 2 });
    localizedEngine.defineNamedRange("Sales", {
      sheetId,
      start: { row: 0, col: 0 },
      end: { row: 1, col: 0 },
    });

    const initial = "=SI(1;SOMME();0)";
    const insertPos = initial.indexOf(")");
    localizedSession.editor.startEditing(initial);
    localizedSession.editor.setEditorSelection(insertPos, insertPos);
    localizedSession.editor.insertFormulaRef({ row: 0, col: 0 });
    localizedSession.editor.extendFormulaRef({ row: 1, col: 0 });

    expect(localizedSession.getState().editValue).toBe("=SI(1;SOMME(Sales);0)");

    localizedSession.editor.finishFormulaRef();
    localizedSession.editor.commitEdit();
    expect(localizedEngine.getCellData(sheetId, 0, 2)?.input).toBe("=IF(1,SUM(Sales),0)");
    expect(unwrapCellValue(localizedEngine.getCellData(sheetId, 0, 2)?.value ?? null)).toBe(25);
  });

  it("quotes sheet names with spaces when inserting refs across sheets", () => {
    const firstSheetId = activeSheetId(session);
    session.sheets.renameSheet(firstSheetId, "Input Data");
    engine.setCellInput(firstSheetId, 0, 0, "50");

    session.sheets.addSheet();
    const secondSheetId = activeSheetId(session);
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.editor.startEditing("=");

    session.sheets.setActiveSheet(firstSheetId);
    session.editor.insertFormulaRef({ row: 0, col: 0 });
    expect(session.getState().editValue).toBe("='Input Data'!A1");

    session.editor.finishFormulaRef();
    session.sheets.setActiveSheet(secondSheetId);
    session.editor.commitEdit();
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

    localizedSession.sheets.renameSheet(firstSheetId, "Input Data");
    localizedEngine.setCellInput(firstSheetId, 0, 0, "50");

    localizedSession.sheets.addSheet();
    const secondSheetId = activeSheetId(localizedSession);
    localizedSession.selection.setActiveCell({ row: 0, col: 0 });

    const initial = "=SI(1;SOMME();0)";
    const insertPos = initial.indexOf(")");
    localizedSession.editor.startEditing(initial);
    localizedSession.editor.setEditorSelection(insertPos, insertPos);

    localizedSession.sheets.setActiveSheet(firstSheetId);
    localizedSession.editor.insertFormulaRef({ row: 0, col: 0 });

    expect(localizedSession.getState().editValue).toBe("=SI(1;SOMME('Input Data'!A1);0)");

    localizedSession.editor.finishFormulaRef();
    localizedSession.sheets.setActiveSheet(secondSheetId);
    localizedSession.editor.commitEdit();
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

    session.sheets.addSheet();
    const secondSheetId = activeSheetId(session);
    expect(secondSheetId).not.toBe(firstSheetId);

    session.sheets.renameSheet(secondSheetId, "Planning");
    expect(engine.getState().sheets[secondSheetId].name).toBe("Planning");

    session.sheets.setActiveSheet(firstSheetId);
    expect(activeSheetId(session)).toBe(firstSheetId);

    session.sheets.removeSheet(secondSheetId);
    expect(engine.getState().sheetOrder).toEqual([firstSheetId]);
  });

  it("exposes sheet tabs and commands through the sheets facet", () => {
    const firstSheetId = activeSheetId(session);
    session.clipboard.copy();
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

    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.clipboard.copy();

    session.selection.setActiveCell({ row: 2, col: 2 });
    session.clipboard.paste();

    expect(cellValue(engine, session, 2, 2)).toBe("A");
    expect(cellValue(engine, session, 2, 3)).toBe("B");
    expect(session.getState().selection.activeCell).toEqual({ row: 2, col: 2 });
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 2, col: 2 },
      end: { row: 2, col: 3 },
    });
  });

  it("copies disjoint cells without capturing or replacing the bounding-box gap", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "=A1+C1");
    engine.setCellInput(sheetId, 0, 2, "30");
    engine.patchBorderEdges(sheetId, [{
      key: createBorderEdgeKey("horizontal", 0, 1),
      owner: "end",
      style: { color: "#dc2626", lineStyle: "solid", width: 2 },
    }]);
    engine.setCellInput(sheetId, 2, 1, "=A3+C3");
    engine.patchBorderEdges(sheetId, [{
      key: createBorderEdgeKey("horizontal", 2, 1),
      owner: "end",
      style: { color: "#2563eb", lineStyle: "dashed", width: 1 },
    }]);

    session.selection.setActiveCell({ row: 0, col: 0 });
    session.selection.addRange({ row: 0, col: 2 });
    session.clipboard.copy();
    expect(Object.keys(session.clipboard.getPayload()!.clipboard.cells).sort()).toEqual([
      "0,0",
      "0,2",
    ]);
    expect(session.clipboard.getPayload()!.clipboard.borderEdges ?? {}).toEqual({});

    const before = engine.createDocumentSnapshot();
    session.selection.setActiveCell({ row: 2, col: 0 });
    expect(session.clipboard.paste()).toEqual({ ok: true });

    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("10");
    expect(engine.getCellData(sheetId, 2, 1)?.input).toBe("=A3+C3");
    expect(engine.getCellData(sheetId, 2, 2)?.input).toBe("30");
    expect(borderStyle(engine, session, 2, 1, "top")).toMatchObject({
      color: "#2563eb",
      lineStyle: "dashed",
      width: 1,
    });
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("=A1+C1");
    expect(borderStyle(engine, session, 0, 1, "top")).toMatchObject({
      color: "#dc2626",
      width: 2,
    });

    const after = engine.createDocumentSnapshot();
    session.undo();
    expect(engine.createDocumentSnapshot()).toEqual(before);
    session.redo();
    expect(engine.createDocumentSnapshot()).toEqual(after);
  });

  it("rejects disjoint cuts without moving bounding-box gaps or recording history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "=A1+C1");
    engine.setCellInput(sheetId, 0, 2, "30");
    engine.patchBorderEdges(sheetId, [{
      key: createBorderEdgeKey("horizontal", 0, 1),
      owner: "end",
      style: { color: "#dc2626", lineStyle: "solid", width: 2 },
    }]);
    const before = engine.createDocumentSnapshot();
    const revisionBefore = engine.getRuntimeRevision();

    session.selection.setActiveCell({ row: 0, col: 0 });
    session.selection.addRange({ row: 0, col: 2 });
    session.clipboard.cut();

    expect(session.clipboard.getPayload()).toBeNull();
    session.selection.setActiveCell({ row: 2, col: 0 });
    expect(session.clipboard.paste()).toEqual({ ok: true });
    expect(engine.createDocumentSnapshot()).toEqual(before);
    expect(engine.getRuntimeRevision()).toBe(revisionBefore);
    expect(session.getState().undoStack).toEqual([]);
    expect(session.getState().redoStack).toEqual([]);
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("=A1+C1");
    expect(borderStyle(engine, session, 0, 1, "top")).toMatchObject({
      color: "#dc2626",
      width: 2,
    });
    expect(engine.getCellData(sheetId, 2, 0)).toBeUndefined();
    expect(engine.getCellData(sheetId, 2, 2)).toBeUndefined();

    session.undo();
    session.redo();
    expect(engine.createDocumentSnapshot()).toEqual(before);
    expect(session.getState().undoStack).toEqual([]);
    expect(session.getState().redoStack).toEqual([]);
  });

  it("preserves an existing clipboard when a disjoint cut is rejected", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "A");
    engine.setCellInput(sheetId, 0, 2, "C");
    engine.setCellInput(sheetId, 0, 4, "keep clipboard");
    session.selection.setActiveCell({ row: 0, col: 4 });
    session.clipboard.copy();
    const clipboardBefore = session.clipboard.getPayload();

    session.selection.setActiveCell({ row: 0, col: 0 });
    session.selection.addRange({ row: 0, col: 2 });
    session.clipboard.cut();

    expect(session.clipboard.getPayload()).toEqual(clipboardBefore);
    expect(session.getState().clipboardMode).toBe("copy");
  });

  it("exposes clipboard commands and overlay state through the clipboard facet", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "A");
    engine.setCellInput(sheetId, 0, 1, "B");

    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.clipboard.copy();

    expect(session.clipboard.copySelectionAsTSV()).toBe("A\tB");
    expect(session.clipboard.getPayload()?.clipboardMode).toBe("copy");
    expect(session.clipboard.getOverlayModel()).toEqual({
      hasClipboard: true,
      mode: "copy",
      visible: true,
    });

    session.selection.setActiveCell({ row: 2, col: 2 });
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

    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.copy();
    session.selection.setRange({ row: 2, col: 2 }, { row: 3, col: 4 });
    session.clipboard.paste();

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

    session.selection.setActiveCell({ row: 0, col: 1 });
    session.clipboard.copy();
    session.selection.setRange({ row: 1, col: 1 }, { row: 2, col: 1 });
    session.clipboard.paste();

    expect(engine.getCellData(sheetId, 1, 1)?.input).toBe("=A2*2");
    expect(engine.getCellData(sheetId, 2, 1)?.input).toBe("=A3*2");
    expect(unwrapCellValue(engine.getCellData(sheetId, 1, 1)?.value ?? null)).toBe(4);
    expect(unwrapCellValue(engine.getCellData(sheetId, 2, 1)?.value ?? null)).toBe(6);
  });

  it("cuts and pastes across sheets", () => {
    const sheet1Id = activeSheetId(session);
    session.sheets.addSheet();
    const sheet2Id = activeSheetId(session);
    session.sheets.setActiveSheet(sheet1Id);
    engine.setCellInput(sheet1Id, 0, 0, "42");
    engine.addListDataValidationRule(sheet1Id, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      source: { kind: "literal", values: ["42"] },
      invalidBehavior: "reject",
      allowBlank: false,
    });
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.cut();

    session.sheets.setActiveSheet(sheet2Id);
    session.selection.setActiveCell({ row: 2, col: 2 });
    session.clipboard.paste();

    expect(unwrapCellValue(engine.getCellData(sheet2Id, 2, 2)?.value ?? null)).toBe(42);
    expect(engine.getCellData(sheet1Id, 0, 0)).toBeUndefined();
    expect(engine.getDataValidationRule(sheet1Id, { row: 0, col: 0 })).toBeNull();
    expect(engine.getDataValidationRule(sheet2Id, { row: 2, col: 2 })?.condition)
      .toMatchObject({
        kind: "list",
        source: { kind: "literal", values: ["42"] },
      });
  });

  it("publishes no source or target changes when a cross-sheet rich cut is rejected", () => {
    const sourceSheetId = activeSheetId(session);
    session.sheets.addSheet();
    const targetSheetId = activeSheetId(session);
    session.sheets.setActiveSheet(sourceSheetId);
    engine.setCellInput(sourceSheetId, 0, 0, "Blocked");
    engine.patchBorderEdges(sourceSheetId, [{
      key: createBorderEdgeKey("horizontal", 0, 0),
      owner: "end",
      style: { color: "#7c3aed", lineStyle: "dashed", width: 2 },
    }]);
    engine.addConditionalFormatRule(sourceSheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      condition: { type: "text", operator: "contains", value: "Blocked" },
      format: { bgColor: "#ede9fe" },
    });
    engine.addListDataValidationRule(sourceSheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      source: { kind: "literal", values: ["Allowed"] },
      invalidBehavior: "reject",
      allowBlank: false,
    });
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.cut();

    session.sheets.setActiveSheet(targetSheetId);
    session.selection.setActiveCell({ row: 2, col: 2 });
    const documentBefore = engine.createDocumentSnapshot();
    const revisionBefore = engine.getRuntimeRevision();
    const clipboardBefore = session.clipboard.getPayload();
    const historyBefore = {
      undoStack: [...session.getState().undoStack],
      redoStack: [...session.getState().redoStack],
    };
    const subscriber = vi.fn();
    const unsubscribe = engine.subscribe(subscriber);

    expect(session.clipboard.paste()).toMatchObject({
      ok: false,
      error: { code: "dataValidation" },
    });
    unsubscribe();

    expect(engine.createDocumentSnapshot()).toEqual(documentBefore);
    expect(engine.getRuntimeRevision()).toBe(revisionBefore);
    expect(subscriber).not.toHaveBeenCalled();
    expect(session.clipboard.getPayload()).toEqual(clipboardBefore);
    expect({
      undoStack: session.getState().undoStack,
      redoStack: session.getState().redoStack,
    }).toEqual(historyBefore);
    expect(engine.getCellData(sourceSheetId, 0, 0)?.input).toBe("Blocked");
    expect(engine.getCellData(targetSheetId, 2, 2)).toBeUndefined();
  });

  it("keeps local formula refs on the source sheet when cutting formulas across sheets", () => {
    const sourceSheetId = activeSheetId(session);
    session.sheets.renameSheet(sourceSheetId, "Input Data");
    engine.setCellInput(sourceSheetId, 0, 0, "10");

    session.sheets.addSheet();
    const targetSheetId = activeSheetId(session);
    engine.setCellInput(targetSheetId, 0, 0, "100");

    session.sheets.setActiveSheet(sourceSheetId);
    engine.setCellInput(sourceSheetId, 0, 1, "=A1+Sheet2!A1");
    session.selection.setActiveCell({ row: 0, col: 1 });
    session.clipboard.cut();

    session.sheets.setActiveSheet(targetSheetId);
    session.selection.setActiveCell({ row: 0, col: 1 });
    session.clipboard.paste();

    const pasted = engine.getCellData(targetSheetId, 0, 1);
    expect(pasted?.input).toBe("='Input Data'!A1+Sheet2!A1");
    expect(unwrapCellValue(pasted?.value ?? null)).toBe(110);
    expect(engine.getCellData(sourceSheetId, 0, 1)).toBeUndefined();
  });

  it("keeps local validation operand refs on the source sheet when cutting across sheets", () => {
    const sourceSheetId = activeSheetId(session);
    session.sheets.addSheet();
    const targetSheetId = activeSheetId(session);
    session.sheets.setActiveSheet(sourceSheetId);
    session.sheets.renameSheet(sourceSheetId, "Input Data");
    engine.setCellInput(sourceSheetId, 0, 1, "3");
    engine.addNumericDataValidationRule(sourceSheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      mode: "decimal",
      operator: "equal",
      operand: "=B1",
      allowBlank: false,
    });
    expect(engine.setCellInput(sourceSheetId, 0, 0, "3")).toEqual({ ok: true });

    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.cut();
    session.sheets.setActiveSheet(targetSheetId);
    session.selection.setActiveCell({ row: 0, col: 2 });
    expect(session.clipboard.paste()).toMatchObject({ ok: true });

    expect(engine.getDataValidationRule(targetSheetId, { row: 0, col: 2 })?.condition)
      .toMatchObject({
        operand: { kind: "formula", formula: "='Input Data'!B1" },
        formulaAnchor: { row: 0, col: 2 },
      });
    expect(engine.setCellInput(targetSheetId, 0, 2, "2")).toMatchObject({ ok: false });
  });

  it("rewrites external validation dependencies when cutting across sheets", () => {
    const sourceSheetId = activeSheetId(session);
    session.sheets.addSheet();
    const targetSheetId = activeSheetId(session);
    session.sheets.setActiveSheet(sourceSheetId);
    session.sheets.renameSheet(sourceSheetId, "Input Data");
    engine.setCellInput(sourceSheetId, 0, 1, "3");
    engine.addNumericDataValidationRule(sourceSheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      mode: "decimal",
      operator: "equal",
      operand: "=B1",
      allowBlank: false,
    });
    expect(engine.setCellInput(sourceSheetId, 0, 0, "3")).toEqual({ ok: true });

    session.selection.setActiveCell({ row: 0, col: 1 });
    session.clipboard.cut();
    session.sheets.setActiveSheet(targetSheetId);
    session.selection.setActiveCell({ row: 0, col: 3 });
    expect(session.clipboard.paste()).toMatchObject({ ok: true });

    expect(engine.getDataValidationRule(sourceSheetId, { row: 0, col: 0 })?.condition)
      .toMatchObject({
        operand: { kind: "formula", formula: "=Sheet2!D1" },
        formulaAnchor: { row: 0, col: 0 },
      });
    expect(engine.getCellData(targetSheetId, 0, 3)?.input).toBe("3");
  });

  it("rewrites internal and external refs when cutting a block on the same sheet", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "=A1*2");
    engine.setCellInput(sheetId, 0, 5, "=B1");

    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.clipboard.cut();
    session.selection.setActiveCell({ row: 0, col: 2 });
    session.clipboard.paste();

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

    session.sheets.addSheet();
    const targetSheetId = activeSheetId(session);
    session.sheets.setActiveSheet(sourceSheetId);
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.clipboard.cut();

    session.sheets.setActiveSheet(targetSheetId);
    session.selection.setActiveCell({ row: 0, col: 2 });
    session.clipboard.paste();

    expect(engine.getCellData(targetSheetId, 0, 3)?.input).toBe("=C1*2");
    expect(engine.getCellData(sourceSheetId, 0, 5)?.input).toBe("=Sheet2!D1");
    expect(unwrapCellValue(engine.getCellData(targetSheetId, 0, 3)?.value ?? null)).toBe(20);
    expect(unwrapCellValue(engine.getCellData(sourceSheetId, 0, 5)?.value ?? null)).toBe(20);
  });

  it("lets copied formulas across sheets stay relative to the destination sheet", () => {
    const sourceSheetId = activeSheetId(session);
    engine.setCellInput(sourceSheetId, 0, 0, "10");
    engine.setCellInput(sourceSheetId, 0, 1, "=A1");

    session.sheets.addSheet();
    const targetSheetId = activeSheetId(session);
    engine.setCellInput(targetSheetId, 0, 0, "100");

    session.sheets.setActiveSheet(sourceSheetId);
    session.selection.setActiveCell({ row: 0, col: 1 });
    session.clipboard.copy();

    session.sheets.setActiveSheet(targetSheetId);
    session.selection.setActiveCell({ row: 0, col: 1 });
    session.clipboard.paste();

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

    session.selection.setActiveCell({ row: 0, col: 4 });
    session.clipboard.copy();
    session.selection.setActiveCell({ row: 0, col: 0 });

    expect(session.clipboard.insertCells("down")).toBe(true);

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

    session.selection.setActiveCell({ row: 0, col: 2 });
    session.clipboard.cut();
    session.selection.setActiveCell({ row: 0, col: 0 });

    expect(session.clipboard.insertCells("down")).toBe(true);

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

    session.selection.setRange({ row: 3, col: 3 }, { row: 3, col: 3 });
    session.clipboard.copy();
    session.selection.setActiveCell({ row: 4, col: 4 });
    session.clipboard.paste();

    expect(engine.getCellData(sheetId, 4, 4)?.input).toBe("=B2+$A2+B$1+$A$1");
  });

  it("exports displayed values as TSV and pastes quoted TSV text", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "=1+1");
    engine.setCellInput(sheetId, 0, 1, "hello\tworld");
    engine.setCellInput(sheetId, 1, 0, "line1\nline2");

    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
    expect(session.clipboard.copySelectionAsTSV()).toBe("2\t\"hello\tworld\"\n\"line1\nline2\"\t");

    session.selection.setActiveCell({ row: 3, col: 3 });
    session.clipboard.pasteText("1\t\"hello\tworld\"\n\"line1\nline2\"\t=1+1");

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

  it("skips blank paste writes while still clearing occupied destination cells", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 3, 4, "clear me");
    engine.formatCells(sheetId, [{ row: 4, col: 3 }], { bold: true });

    session.selection.setActiveCell({ row: 3, col: 3 });
    expect(session.clipboard.pasteText("kept\t\n\tkept too")).toEqual({ ok: true });

    expect(engine.getCellData(sheetId, 3, 3)?.input).toBe("kept");
    expect(engine.getCellData(sheetId, 3, 4)).toBeUndefined();
    expect(engine.getCellData(sheetId, 4, 3)).toBeUndefined();
    expect(engine.getCellData(sheetId, 4, 4)?.input).toBe("kept too");
  });

  it("expands the workbook grid to fit pasted text and keeps it in paste history", () => {
    const smallEngine = new SpreadsheetEngine({ persistence: null, rows: 2, cols: 2 });
    const smallSession = new SpreadsheetSession(smallEngine);
    const sheetId = activeSheetId(smallSession);
    const siblingSheetId = smallEngine.addSheet();

    smallSession.selection.setActiveCell({ row: 1, col: 1 });
    expect(smallSession.clipboard.pasteText("B2\tC2\tD2\nB3\tC3\tD3")).toEqual({ ok: true });

    expect(smallEngine.getState().config).toEqual({ rows: 3, cols: 4 });
    expect(smallEngine.getSheetGridSize(sheetId)).toEqual({ rows: 3, cols: 4 });
    expect(smallEngine.getSheetGridSize(siblingSheetId)).toEqual({ rows: 2, cols: 2 });
    expect(smallSession.getState().selection.ranges[0]).toEqual({
      start: { row: 1, col: 1 },
      end: { row: 2, col: 3 },
    });
    const pasteHistoryEntry = smallSession.getState().undoStack.slice(-1)[0];
    expect(pasteHistoryEntry?.kind).toBe("cellRange");
    if (pasteHistoryEntry?.kind !== "cellRange") {
      throw new Error("Expected sparse range history for plain text paste.");
    }
    expect(pasteHistoryEntry.after).toBeUndefined();
    expect(smallSession.grid.getGridSize()).toEqual({ rows: 3, cols: 4 });
    smallSession.sheets.setActiveSheet(siblingSheetId);
    expect(smallSession.grid.getGridSize()).toEqual({ rows: 2, cols: 2 });
    smallSession.sheets.setActiveSheet(sheetId);
    expect(smallEngine.getCellData(sheetId, 2, 3)?.input).toBe("D3");

    smallSession.undo();
    expect(smallEngine.getState().config).toEqual({ rows: 2, cols: 2 });
    expect(smallEngine.getSheetGridSize(sheetId)).toEqual({ rows: 2, cols: 2 });
    expect(smallEngine.getSheetGridSize(siblingSheetId)).toEqual({ rows: 2, cols: 2 });
    expect(smallEngine.getCellData(sheetId, 2, 3)).toBeUndefined();
    expect(pasteHistoryEntry.after).toBeDefined();

    smallSession.redo();
    expect(smallEngine.getState().config).toEqual({ rows: 3, cols: 4 });
    expect(smallEngine.getSheetGridSize(sheetId)).toEqual({ rows: 3, cols: 4 });
    expect(smallEngine.getSheetGridSize(siblingSheetId)).toEqual({ rows: 2, cols: 2 });
    expect(smallEngine.getCellData(sheetId, 2, 3)?.input).toBe("D3");
  });

  it("falls back to full paste history when the sheet contains a table", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Name");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    expect(session.tables.createFromSelection({ name: "Products" })).not.toBeNull();

    session.selection.setActiveCell({ row: 4, col: 4 });
    expect(session.clipboard.pasteText("outside table")).toEqual({ ok: true });

    expect(session.getState().undoStack.slice(-1)[0]?.kind).toBe("snapshot");
  });

  it("expands the workbook grid to fit internal clipboard pastes", () => {
    const smallEngine = new SpreadsheetEngine({ persistence: null, rows: 2, cols: 2 });
    const smallSession = new SpreadsheetSession(smallEngine);
    const sheetId = activeSheetId(smallSession);

    smallEngine.setCellInput(sheetId, 0, 0, "A1");
    smallEngine.setCellInput(sheetId, 0, 1, "B1");
    smallSession.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    smallSession.clipboard.copy();
    smallSession.selection.setActiveCell({ row: 1, col: 1 });
    expect(smallSession.clipboard.paste()).toEqual({ ok: true });

    expect(smallEngine.getState().config).toEqual({ rows: 2, cols: 3 });
    expect(smallEngine.getCellData(sheetId, 1, 1)?.input).toBe("A1");
    expect(smallEngine.getCellData(sheetId, 1, 2)?.input).toBe("B1");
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

    localizedSession.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });

    expect(localizedSession.clipboard.copySelectionAsTSV()).toBe("1,5\t2,75\nVRAI\t");
  });

  it("turns shifted refs that move out of bounds into #REF!", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 1, "=A1");

    session.selection.setRange({ row: 0, col: 1 }, { row: 0, col: 1 });
    session.clipboard.copy();
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.paste();

    const pasted = engine.getCellData(sheetId, 0, 0);
    expect(pasted?.input).toBe("=#REF!");
    expect(pasted?.value).toBeInstanceOf(SpreadsheetError);
    expect((pasted?.value as SpreadsheetError).type).toBe(ErrorType.REF);
  });

  it("pastes copied formula results as frozen values", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "=A1*2");

    session.selection.setRange({ row: 0, col: 1 }, { row: 0, col: 1 });
    session.clipboard.copy();

    engine.setCellInput(sheetId, 0, 0, "25");
    session.selection.setActiveCell({ row: 2, col: 2 });
    session.clipboard.pasteSpecial("values");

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
    localizedSession.selection.setRange({ row: 1, col: 0 }, { row: 1, col: 0 });
    localizedSession.toolbar.formatSelectedCells({ displayFormat: "#,##0.00" });
    localizedSession.clipboard.copy();

    localizedSession.selection.setActiveCell({ row: 3, col: 0 });
    localizedSession.clipboard.pasteSpecial("values");

    const pasted = localizedEngine.getCellData(sheetId, 3, 0);
    expect(pasted?.input).toBe("92307,69");
    expect(unwrapCellValue(pasted?.value ?? null)).toBe(92307.69);
  });

  it("pastes formats and border configuration without replacing content", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Source");
    engine.setCellInput(sheetId, 0, 1, "Format");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.toolbar.formatSelectedCells({ bold: true, bgColor: "#ffee88" });
    session.toolbar.applyBorderPreset("all");
    session.clipboard.copy();

    engine.setCellInput(sheetId, 3, 3, "Keep");
    engine.setCellInput(sheetId, 3, 4, "Text");
    session.selection.setRange({ row: 3, col: 3 }, { row: 3, col: 4 });
    session.toolbar.formatSelectedCells({ italic: true, textColor: "#123456" });
    session.toolbar.applyBorderPreset("outer");

    session.selection.setActiveCell({ row: 3, col: 3 });
    session.clipboard.pasteSpecial("formats");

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
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    expect(session.conditionalFormats.addRule(
      { type: "formula", formula: "=A1>1" },
      { bgColor: "#fce8e6" },
    )).toBe(true);
    expect(session.conditionalFormats.addRule(
      {
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=A1-1" },
      },
      { textColor: "#123456" },
    )).toBe(true);
    expect(session.conditionalFormats.addRule(
      {
        type: "iconSet",
        iconSet: "3Arrows",
        thresholds: [
          { type: "formula", value: { kind: "formula", formula: "=A1" } },
          { type: "percent", value: { kind: "formula", formula: "=A1+1" }, inclusive: false },
        ],
      },
      {},
    )).toBe(true);
    session.clipboard.copy();
    expect(session.clipboard.getPayload()?.clipboard.conditionalFormats).toHaveLength(3);

    engine.setCellInput(sheetId, 4, 3, "2");
    engine.setCellInput(sheetId, 5, 3, "0");
    expect(session.conditionalFormats.addGreaterThanRule(
      0,
      { textColor: "#0b8043" },
      [{ start: { row: 4, col: 3 }, end: { row: 5, col: 3 } }],
    )).toBe(true);

    session.selection.setActiveCell({ row: 4, col: 3 });
    session.clipboard.pasteSpecial("formats");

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
    const pastedIconSetRule = rules.find((rule) => (
      rule.condition.type === "iconSet"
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
    expect(pastedIconSetRule?.condition).toEqual({
      type: "iconSet",
      iconSet: "3Arrows",
      thresholds: [
        { type: "formula", value: { kind: "formula", formula: "=D5" } },
        { type: "percent", value: { kind: "formula", formula: "=D5+1" }, inclusive: false },
      ],
    });
    expect(effectiveCell(engine, session, 4, 3)?.format?.bgColor).toBe("#fce8e6");
    expect(effectiveCell(engine, session, 4, 3)?.format?.textColor).toBe("#123456");
    expect(effectiveCell(engine, session, 5, 3)?.format?.bgColor).toBeUndefined();

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getState().sheets[sheetId].conditionalFormats).toHaveLength(4);
    expect(effectiveCell(engine, session, 4, 3)?.format?.textColor).toBe("#0b8043");
  });

  it("copies clipped data validation rules and replaces destination validation before writing", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Allowed");
    engine.setCellInput(sheetId, 1, 0, "Allowed");
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
      source: { kind: "literal", values: ["Allowed"] },
      invalidBehavior: "reject",
      allowBlank: false,
    });

    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.copy();

    const clipboardRule = session.clipboard.getPayload()?.clipboard.dataValidationRules?.[0];
    expect(clipboardRule?.ranges).toEqual([
      { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
    ]);

    engine.setCellInput(sheetId, 3, 3, "Other");
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 3, col: 3 }, end: { row: 3, col: 3 } }],
      source: { kind: "literal", values: ["Other"] },
      invalidBehavior: "reject",
      allowBlank: false,
    });

    session.selection.setActiveCell({ row: 3, col: 3 });
    expect(session.clipboard.paste()).toMatchObject({ ok: true });
    expect(engine.getCellData(sheetId, 3, 3)?.input).toBe("Allowed");
    expect(engine.getDataValidationRule(sheetId, { row: 3, col: 3 })?.condition)
      .toMatchObject({
        kind: "list",
        source: { kind: "literal", values: ["Allowed"] },
      });
    expect(engine.getDataValidationRule(sheetId, { row: 1, col: 0 })).not.toBeNull();

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getCellData(sheetId, 3, 3)?.input).toBe("Other");
    expect(engine.getDataValidationRule(sheetId, { row: 3, col: 3 })?.condition)
      .toMatchObject({
        kind: "list",
        source: { kind: "literal", values: ["Other"] },
      });
  });

  it("reanchors formula validation operands for clipped copy and preserves references on cut", () => {
    const sheetId = activeSheetId(session);
    engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 1, input: "3" },
      { kind: "input", sheetId, row: 1, col: 1, input: "4" },
    ]);
    engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
      mode: "decimal",
      operator: "equal",
      operand: "=B1",
      allowBlank: false,
    });
    expect(engine.setCellInput(sheetId, 0, 0, "3")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 1, 0, "4")).toEqual({ ok: true });

    session.selection.setActiveCell({ row: 1, col: 0 });
    session.clipboard.copy();
    engine.setCellInput(sheetId, 0, 4, "4");
    session.selection.setActiveCell({ row: 0, col: 3 });
    expect(session.clipboard.pasteSpecial("validation")).toMatchObject({ ok: true });
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 3 })?.condition)
      .toMatchObject({
        operand: { kind: "formula", formula: "=E1" },
        formulaAnchor: { row: 0, col: 3 },
      });
    expect(engine.setCellInput(sheetId, 0, 3, "4")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 0, 3, "3")).toMatchObject({ ok: false });

    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.cut();
    session.selection.setActiveCell({ row: 2, col: 3 });
    expect(session.clipboard.paste()).toMatchObject({ ok: true });
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 3 })?.condition)
      .toMatchObject({
        operand: { kind: "formula", formula: "=B1" },
        formulaAnchor: { row: 2, col: 3 },
      });
  });

  it("rewrites validation operand refs that move inside a cut block", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 1, "3");
    engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      mode: "decimal",
      operator: "equal",
      operand: "=B1",
      allowBlank: false,
    });
    expect(engine.setCellInput(sheetId, 0, 0, "3")).toEqual({ ok: true });

    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.clipboard.cut();
    session.selection.setActiveCell({ row: 0, col: 3 });
    expect(session.clipboard.paste()).toMatchObject({ ok: true });
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 3 })?.condition)
      .toMatchObject({
        operand: { kind: "formula", formula: "=E1" },
        formulaAnchor: { row: 0, col: 3 },
      });
  });

  it("rewrites dependent validation operands outside a cut block", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 1, "3");
    engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      mode: "decimal",
      operator: "equal",
      operand: "=B1",
      allowBlank: false,
    });
    expect(engine.setCellInput(sheetId, 0, 0, "3")).toEqual({ ok: true });

    session.selection.setActiveCell({ row: 0, col: 1 });
    session.clipboard.cut();
    session.selection.setActiveCell({ row: 0, col: 3 });
    expect(session.clipboard.paste()).toMatchObject({ ok: true });
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition)
      .toMatchObject({
        operand: { kind: "formula", formula: "=D1" },
        formulaAnchor: { row: 0, col: 0 },
      });
    expect(engine.setCellInput(sheetId, 0, 0, "2")).toMatchObject({ ok: false });

    session.undo();
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition)
      .toMatchObject({ operand: { kind: "formula", formula: "=B1" } });
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("3");
    expect(engine.getCellData(sheetId, 0, 3)).toBeUndefined();
  });

  it("pastes validation alone while values-only paste preserves destination validation", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Allowed");
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      source: { kind: "literal", values: ["Allowed"] },
      invalidBehavior: "reject",
      allowBlank: false,
    });
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.copy();

    engine.setCellInput(sheetId, 3, 3, "Keep");
    session.selection.setActiveCell({ row: 3, col: 3 });
    expect(session.clipboard.pasteSpecial("validation")).toMatchObject({ ok: true });
    expect(engine.getCellData(sheetId, 3, 3)?.input).toBe("Keep");
    expect(engine.getDataValidationRule(sheetId, { row: 3, col: 3 })?.condition)
      .toMatchObject({
        kind: "list",
        source: { kind: "literal", values: ["Allowed"] },
      });

    engine.clearDataValidationRules(sheetId, [
      { start: { row: 3, col: 3 }, end: { row: 3, col: 3 } },
    ]);
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 3, col: 3 }, end: { row: 3, col: 3 } }],
      source: { kind: "literal", values: ["Keep"] },
      invalidBehavior: "reject",
      allowBlank: false,
    });
    expect(session.clipboard.pasteSpecial("formats")).toMatchObject({ ok: true });
    expect(engine.getDataValidationRule(sheetId, { row: 3, col: 3 })?.condition)
      .toMatchObject({
        kind: "list",
        source: { kind: "literal", values: ["Keep"] },
      });
    expect(session.clipboard.pasteSpecial("values")).toMatchObject({
      ok: false,
      error: { code: "dataValidation" },
    });
    expect(engine.getCellData(sheetId, 3, 3)?.input).toBe("Keep");
    expect(engine.getDataValidationRule(sheetId, { row: 3, col: 3 })?.condition)
      .toMatchObject({
        kind: "list",
        source: { kind: "literal", values: ["Keep"] },
      });
  });

  it("clears destination validation when normal paste comes from unvalidated cells", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Free");
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.copy();

    engine.setCellInput(sheetId, 2, 2, "Restricted");
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 2, col: 2 }, end: { row: 2, col: 2 } }],
      source: { kind: "literal", values: ["Restricted"] },
      invalidBehavior: "reject",
      allowBlank: false,
    });
    session.selection.setActiveCell({ row: 2, col: 2 });

    expect(session.clipboard.paste()).toMatchObject({ ok: true });
    expect(engine.getCellData(sheetId, 2, 2)?.input).toBe("Free");
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 2 })).toBeNull();
  });

  it("tiles validation-only paste while keeping list source references absolute", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 5, "Open");
    engine.setCellInput(sheetId, 1, 5, "Closed");
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      source: {
        kind: "range",
        sheetId,
        range: { start: { row: 0, col: 5 }, end: { row: 1, col: 5 } },
      },
      invalidBehavior: "reject",
    });

    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.copy();
    session.selection.setRange({ row: 2, col: 2 }, { row: 3, col: 3 });
    expect(session.clipboard.pasteSpecial("validation")).toMatchObject({ ok: true });

    expect(engine.getDataValidationRules(sheetId)).toHaveLength(2);
    expect(engine.getDataValidationRule(sheetId, { row: 3, col: 3 })?.ranges).toEqual([{
      start: { row: 2, col: 2 },
      end: { row: 3, col: 3 },
    }]);
    for (let row = 2; row <= 3; row += 1) {
      for (let col = 2; col <= 3; col += 1) {
        expect(engine.getDataValidationRule(sheetId, { row, col })?.condition).toMatchObject({
          kind: "list",
          source: {
            kind: "range",
            sheetId,
            range: { start: { row: 0, col: 5 }, end: { row: 1, col: 5 } },
          },
        });
      }
    }
  });

  it("moves reject-mode validation on cut without rejecting the source clear", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Allowed");
    engine.setCellInput(sheetId, 1, 0, "Allowed");
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
      source: { kind: "literal", values: ["Allowed"] },
      invalidBehavior: "reject",
      allowBlank: false,
    });

    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.cut();
    session.selection.setActiveCell({ row: 2, col: 2 });
    expect(session.clipboard.paste()).toMatchObject({ ok: true });

    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })).toBeNull();
    expect(engine.getDataValidationRule(sheetId, { row: 1, col: 0 })).not.toBeNull();
    expect(engine.getCellData(sheetId, 2, 2)?.input).toBe("Allowed");
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 2 })?.condition)
      .toMatchObject({
        kind: "list",
        source: { kind: "literal", values: ["Allowed"] },
      });

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("Allowed");
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })).not.toBeNull();
    expect(engine.getDataValidationRule(sheetId, { row: 1, col: 0 })).not.toBeNull();
    expect(engine.getCellData(sheetId, 2, 2)).toBeUndefined();
  });

  it.each(["reject", "warn"] as const)(
    "cuts overlapping validated ranges without transient %s-mode failures or warnings",
    (invalidBehavior) => {
      const sheetId = activeSheetId(session);
      engine.setCellInput(sheetId, 0, 0, "One");
      engine.setCellInput(sheetId, 1, 0, "Two");
      engine.addListDataValidationRule(sheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
        source: { kind: "literal", values: ["One", "Two"] },
        invalidBehavior,
        allowBlank: false,
      });

      session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
      session.clipboard.cut();
      session.selection.setActiveCell({ row: 1, col: 0 });

      expect(session.clipboard.paste()).toEqual({ ok: true });
      expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
      expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("One");
      expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Two");
      expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })).toBeNull();
      expect(engine.getDataValidationRule(sheetId, { row: 1, col: 0 })).not.toBeNull();
      expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })).not.toBeNull();
    },
  );

  it("rolls validation replacement back when the pasted value is rejected", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "=A1");
    engine.patchBorderEdges(sheetId, [{
      key: createBorderEdgeKey("horizontal", 0, 1),
      owner: "end",
      style: { color: "#16a34a", lineStyle: "dashed", width: 2 },
    }]);
    engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
      condition: { type: "formula", formula: "=B1>0" },
      format: { bgColor: "#dcfce7" },
    });
    engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
      mode: "decimal",
      operator: "greaterThan",
      operand: 0,
      invalidBehavior: "reject",
      allowBlank: false,
    });
    session.selection.setActiveCell({ row: 0, col: 1 });
    session.clipboard.copy();

    engine.setCellInput(sheetId, 0, 2, "-1");
    engine.setCellInput(sheetId, 0, 3, "Keep");
    engine.patchBorderEdges(sheetId, [{
      key: createBorderEdgeKey("horizontal", 0, 3),
      owner: "end",
      style: { color: "#dc2626", lineStyle: "solid", width: 1 },
    }]);
    engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 0, col: 3 }, end: { row: 0, col: 3 } }],
      condition: { type: "text", operator: "contains", value: "Keep" },
      format: { textColor: "#dc2626" },
    });
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 3 }, end: { row: 0, col: 3 } }],
      source: { kind: "literal", values: ["Keep"] },
      invalidBehavior: "reject",
      allowBlank: false,
    });

    session.selection.setActiveCell({ row: 0, col: 3 });
    const documentBefore = engine.createDocumentSnapshot();
    const revisionBefore = engine.getRuntimeRevision();
    const historyBefore = {
      undoStack: [...session.getState().undoStack],
      redoStack: [...session.getState().redoStack],
    };
    const clipboardBefore = session.clipboard.getPayload();
    const subscriber = vi.fn();
    const unsubscribe = engine.subscribe(subscriber);
    expect(session.clipboard.paste()).toMatchObject({
      ok: false,
      error: { code: "dataValidation" },
    });
    unsubscribe();

    expect(engine.createDocumentSnapshot()).toEqual(documentBefore);
    expect(engine.getRuntimeRevision()).toBe(revisionBefore);
    expect(subscriber).not.toHaveBeenCalled();
    expect({
      undoStack: session.getState().undoStack,
      redoStack: session.getState().redoStack,
    }).toEqual(historyBefore);
    expect(session.clipboard.getPayload()).toEqual(clipboardBefore);
  });

  it("moves conditional format coverage on cut and paste", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "9");
    engine.setCellInput(sheetId, 0, 1, "9");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    expect(session.conditionalFormats.addGreaterThanRule(5, { bgColor: "#fce8e6" })).toBe(true);

    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
    session.clipboard.cut();
    session.selection.setActiveCell({ row: 0, col: 2 });
    session.clipboard.paste();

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
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.toolbar.applyBorderPreset("right");

    session.toolbar.setNextBorderColor("#ff0000");
    session.toolbar.setNextBorderWidth(3);
    session.selection.setActiveCell({ row: 0, col: 1 });
    session.toolbar.applyBorderPreset("left");

    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.clipboard.copy();

    session.selection.setActiveCell({ row: 2, col: 2 });
    session.clipboard.paste();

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
    session.selection.setRange({ row: 0, col: 1 }, { row: 0, col: 1 });
    session.clipboard.copy();

    engine.setCellInput(sheetId, 2, 2, "Placeholder");
    session.selection.setActiveCell({ row: 2, col: 2 });
    session.toolbar.formatSelectedCells({ textColor: "#00aa00" });

    session.clipboard.pasteSpecial("formula");

    const pasted = engine.getCellData(sheetId, 2, 2);
    expect(pasted?.input).toBe("=B3");
    expect(pasted?.format).toMatchObject({ textColor: "#00aa00" });
  });

  it("pastes copied column widths without replacing cells", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "A");
    engine.setCellInput(sheetId, 0, 1, "B");
    session.structural.setColumnWidth(0, 140);

    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.clipboard.copy();

    session.structural.setColumnWidth(3, 80);
    session.structural.setColumnWidth(4, 160);
    session.selection.setActiveCell({ row: 4, col: 3 });
    session.clipboard.pasteSpecial("column-width");

    expect(engine.getState().sheets[sheetId].columnWidths[3]).toBe(140);
    expect(engine.getState().sheets[sheetId].columnWidths[4]).toBeUndefined();
    expect(engine.getCellData(sheetId, 4, 3)).toBeUndefined();
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 4, col: 3 },
      end: { row: 4, col: 4 },
    });

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });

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

    session.selection.setRange({ row: 0, col: 1 }, { row: 0, col: 1 });
    session.selection.autofillTo({ row: 2, col: 1 });

    expect(engine.getCellData(sheetId, 1, 1)?.input).toBe("=A2");
    expect(engine.getCellData(sheetId, 2, 1)?.input).toBe("=A3");
    expect(cellValue(engine, session, 1, 1)).toBe(20);
    expect(cellValue(engine, session, 2, 1)).toBe(30);
    expect(session.getState().selection.ranges[0].end).toEqual({ row: 2, col: 1 });
  });

  it.each([
    ["up", { row: 2, col: 4 }, { row: 2, col: 4 }, "=AND(E3=$J$1,Gate=$J$1)", { row: 2, col: 4 }],
    ["down", { row: 6, col: 4 }, { row: 6, col: 4 }, "=AND(E6=$J$1,Gate=$J$1)", { row: 5, col: 4 }],
    ["left", { row: 4, col: 2 }, { row: 4, col: 2 }, "=AND(C5=$J$1,Gate=$J$1)", { row: 4, col: 2 }],
    ["right", { row: 4, col: 6 }, { row: 4, col: 6 }, "=AND(F5=$J$1,Gate=$J$1)", { row: 4, col: 5 }],
  ] as const)(
    "tiles custom-formula validation %s while preserving absolute and named references",
    (_direction, target, farthest, expectedFormula, expectedAnchor) => {
      const sheetId = activeSheetId(session);
      engine.setCellInput(sheetId, 0, 9, "1");
      expect(engine.defineNamedRange("Gate", {
        sheetId,
        start: { row: 0, col: 9 },
        end: { row: 0, col: 9 },
      })).toBe(true);
      engine.setCellInput(sheetId, 4, 4, "1");
      engine.addCustomFormulaDataValidationRule(sheetId, {
        ranges: [{ start: { row: 4, col: 4 }, end: { row: 4, col: 4 } }],
        formula: "=AND(E5=$J$1,Gate=$J$1)",
        allowBlank: false,
      });

      const extension = normalizeBounds({
        start: target,
        end: target.row === 4
          ? { row: 4, col: target.col < 4 ? 3 : 5 }
          : { row: target.row < 4 ? 3 : 5, col: 4 },
      });
      engine.addListDataValidationRule(sheetId, {
        ranges: [{ start: extension.topLeft, end: extension.bottomRight }],
        source: { kind: "literal", values: ["old"] },
      });

      session.selection.setActiveCell({ row: 4, col: 4 });
      session.selection.autofillTo(target);

      expect(engine.getCellData(sheetId, farthest.row, farthest.col)?.input).toBe("1");
      expect(engine.getDataValidationRule(sheetId, farthest)?.condition).toEqual({
        kind: "customFormula",
        formula: expectedFormula,
        formulaAnchor: expectedAnchor,
      });
      expect(engine.getDataValidationRule(sheetId, farthest)?.ranges).toEqual([
        { start: extension.topLeft, end: extension.bottomRight },
      ]);
      expect(engine.setCellInput(sheetId, farthest.row, farthest.col, "2"))
        .toMatchObject({ ok: false, error: { code: "dataValidation" } });
    },
  );

  it("rebases relative formula operands across repeated validation tiles", () => {
    const sheetId = activeSheetId(session);
    engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 0, input: "1" },
      { kind: "input", sheetId, row: 1, col: 0, input: "2" },
      { kind: "input", sheetId, row: 0, col: 1, input: "0" },
      { kind: "input", sheetId, row: 1, col: 1, input: "1" },
      { kind: "input", sheetId, row: 2, col: 1, input: "2" },
      { kind: "input", sheetId, row: 3, col: 1, input: "3" },
      { kind: "input", sheetId, row: 0, col: 2, input: "10" },
    ]);
    engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
      mode: "decimal",
      operator: "between",
      operand: "=B1",
      operand2: "=$C$1",
      allowBlank: false,
    });

    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    session.selection.autofillTo({ row: 3, col: 0 });

    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })?.condition)
      .toEqual({
        kind: "number",
        mode: "decimal",
        operator: "between",
        operand: { kind: "formula", formula: "=B3" },
        operand2: { kind: "formula", formula: "=$C$1" },
        formulaAnchor: { row: 2, col: 0 },
      });
    expect(cellValue(engine, session, 2, 0)).toBe(3);
    expect(cellValue(engine, session, 3, 0)).toBe(4);
  });

  it("reanchors a clipped upward validation tile inside the worksheet", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 5, "1");
    for (let row = 1; row <= 3; row += 1) {
      engine.setCellInput(sheetId, row, 0, "1");
    }
    engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 3, col: 0 } }],
      formula: "=A2=$F$1",
      allowBlank: false,
    });

    session.selection.setRange({ row: 1, col: 0 }, { row: 3, col: 0 });
    session.selection.autofillTo({ row: 0, col: 0 });

    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("1");
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition)
      .toEqual({
        kind: "customFormula",
        formula: "=A1=$F$1",
        formulaAnchor: { row: 0, col: 0 },
      });
  });

  it("does not coalesce valid upward formula tiles into a lossy #REF boundary group", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 3, 0, "1");
    engine.setCellInput(sheetId, 5, 0, "1");
    engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges: [{ start: { row: 5, col: 0 }, end: { row: 5, col: 0 } }],
      formula: "=AND(A6=1,A4=1)",
      allowBlank: false,
    });

    session.selection.setActiveCell({ row: 5, col: 0 });
    session.selection.autofillTo({ row: 0, col: 0 });

    expect(engine.getDataValidationRules(sheetId)).toHaveLength(3);
    const boundaryRule = engine.getDataValidationRule(sheetId, { row: 1, col: 0 });
    expect(boundaryRule?.ranges).toEqual([{
      start: { row: 0, col: 0 },
      end: { row: 1, col: 0 },
    }]);
    expect(boundaryRule?.condition.kind === "customFormula"
      ? boundaryRule.condition.formula
      : "").toContain("#REF!");
    expect(engine.getDataValidationRule(sheetId, { row: 4, col: 0 })).toMatchObject({
      ranges: [{ start: { row: 2, col: 0 }, end: { row: 4, col: 0 } }],
      condition: {
        kind: "customFormula",
        formula: "=AND(A3=1,A1=1)",
        formulaAnchor: { row: 2, col: 0 },
      },
    });
    expect(engine.setCellInput(sheetId, 4, 0, "2"))
      .toMatchObject({ ok: false, error: { code: "dataValidation" } });
    expect(engine.getCellData(sheetId, 4, 0)?.input).toBe("1");
  });

  it("does not coalesce valid leftward formula tiles into a lossy #REF boundary group", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 3, "1");
    engine.setCellInput(sheetId, 0, 5, "1");
    engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 5 }, end: { row: 0, col: 5 } }],
      formula: "=AND(F1=1,D1=1)",
      allowBlank: false,
    });

    session.selection.setActiveCell({ row: 0, col: 5 });
    session.selection.autofillTo({ row: 0, col: 0 });

    expect(engine.getDataValidationRules(sheetId)).toHaveLength(3);
    const boundaryRule = engine.getDataValidationRule(sheetId, { row: 0, col: 1 });
    expect(boundaryRule?.ranges).toEqual([{
      start: { row: 0, col: 0 },
      end: { row: 0, col: 1 },
    }]);
    expect(boundaryRule?.condition.kind === "customFormula"
      ? boundaryRule.condition.formula
      : "").toContain("#REF!");
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 4 })).toMatchObject({
      ranges: [{ start: { row: 0, col: 2 }, end: { row: 0, col: 4 } }],
      condition: {
        kind: "customFormula",
        formula: "=AND(C1=1,A1=1)",
        formulaAnchor: { row: 0, col: 2 },
      },
    });
    expect(engine.setCellInput(sheetId, 0, 4, "2"))
      .toMatchObject({ ok: false, error: { code: "dataValidation" } });
    expect(engine.getCellData(sheetId, 0, 4)?.input).toBe("1");
  });

  it("extends arithmetic series when dragging down", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");

    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    session.selection.autofillTo({ row: 4, col: 0 });

    expect(cellValue(engine, session, 2, 0)).toBe(3);
    expect(cellValue(engine, session, 3, 0)).toBe(4);
    expect(cellValue(engine, session, 4, 0)).toBe(5);
  });

  it("tiles partial validation coverage through a series and clears uncovered destinations", () => {
    const sheetId = activeSheetId(session);
    engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 0, input: "1" },
      { kind: "input", sheetId, row: 1, col: 0, input: "2" },
      { kind: "input", sheetId, row: 0, col: 5, input: "1" },
      { kind: "input", sheetId, row: 1, col: 5, input: "3" },
      { kind: "input", sheetId, row: 2, col: 5, input: "5" },
    ]);
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      source: {
        kind: "range",
        sheetId,
        range: { start: { row: 0, col: 5 }, end: { row: 2, col: 5 } },
      },
      allowBlank: false,
    });
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 2, col: 0 }, end: { row: 5, col: 0 } }],
      source: { kind: "literal", values: ["old"] },
    });

    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    session.selection.autofillTo({ row: 5, col: 0 });

    expect([2, 3, 4, 5].map((row) => cellValue(engine, session, row, 0)))
      .toEqual([3, 4, 5, 6]);
    for (const row of [2, 4]) {
      expect(engine.getDataValidationRule(sheetId, { row, col: 0 })?.condition)
        .toMatchObject({
          kind: "list",
          source: {
            kind: "range",
            sheetId,
            range: { start: { row: 0, col: 5 }, end: { row: 2, col: 5 } },
          },
        });
    }
    for (const row of [3, 5]) {
      expect(engine.getDataValidationRule(sheetId, { row, col: 0 })).toBeNull();
    }
  });

  it("coalesces a 5,000-row validated fill into one atomic destination mutation", () => {
    const scaleEngine = new SpreadsheetEngine({
      persistence: null,
      rows: 5_000,
      cols: 2,
    });
    const scaleSession = new SpreadsheetSession(scaleEngine);
    const sheetId = activeSheetId(scaleSession);
    scaleEngine.setCellInput(sheetId, 0, 0, "1");
    scaleEngine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      source: { kind: "literal", values: ["1"] },
      allowBlank: false,
    });
    const notify = vi.fn();
    const unsubscribe = scaleEngine.subscribe(notify);
    const undoDepth = scaleSession.getState().undoStack.length;

    scaleSession.selection.setActiveCell({ row: 0, col: 0 });
    scaleSession.selection.autofillTo({ row: 4_999, col: 0 });
    unsubscribe();

    expect(scaleEngine.getCellData(sheetId, 4_999, 0)?.input).toBe("1");
    expect(scaleEngine.getDataValidationRules(sheetId)).toHaveLength(2);
    expect(scaleEngine.getDataValidationRule(sheetId, { row: 4_999, col: 0 })?.ranges)
      .toEqual([{
        start: { row: 1, col: 0 },
        end: { row: 4_999, col: 0 },
      }]);
    expect(notify).toHaveBeenCalledTimes(1);
    expect(scaleSession.getState().undoStack).toHaveLength(undoDepth + 1);
  });

  it("rolls back destination cells and validation when a series fill is rejected", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
      mode: "wholeNumber",
      operator: "lessThan",
      operand: 3,
      allowBlank: false,
    });
    engine.setCellInput(sheetId, 2, 0, "keep");
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 2, col: 0 }, end: { row: 3, col: 0 } }],
      source: { kind: "literal", values: ["keep"] },
      allowBlank: true,
    });
    const undoDepth = session.getState().undoStack.length;

    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    session.selection.autofillTo({ row: 3, col: 0 });

    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("keep");
    expect(engine.getCellData(sheetId, 3, 0)).toBeUndefined();
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })?.condition)
      .toMatchObject({ kind: "list", source: { kind: "literal", values: ["keep"] } });
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 0 },
    });
    expect(session.getState().undoStack).toHaveLength(undoDepth);
  });

  it("extends decimal arithmetic series with normalized inputs", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "0.1");
    engine.setCellInput(sheetId, 1, 0, "0.2");

    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    session.selection.autofillTo({ row: 4, col: 0 });

    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("0.3");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("0.4");
    expect(engine.getCellData(sheetId, 4, 0)?.input).toBe("0.5");
    expect(cellValue(engine, session, 4, 0)).toBe(0.5);
  });

  it("extends date series when dragging down", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "1/1/2024");
    engine.setCellInput(sheetId, 1, 0, "1/2/2024");

    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    session.selection.autofillTo({ row: 4, col: 0 });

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

    gbSession.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    gbSession.selection.autofillTo({ row: 3, col: 0 });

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

  it("undoes and redoes autofilled cells and validation as one operation", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
      source: { kind: "literal", values: ["1", "2", "3", "4"] },
      allowBlank: false,
    });
    const undoDepth = session.getState().undoStack.length;

    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    session.selection.autofillTo({ row: 3, col: 0 });
    expect(session.getState().undoStack).toHaveLength(undoDepth + 1);
    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });

    expect(cellValue(engine, session, 2, 0)).toBeNull();
    expect(cellValue(engine, session, 3, 0)).toBeNull();
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })).toBeNull();

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(cellValue(engine, session, 2, 0)).toBe(3);
    expect(cellValue(engine, session, 3, 0)).toBe(4);
    expect(engine.getDataValidationRule(sheetId, { row: 3, col: 0 })?.condition)
      .toMatchObject({ kind: "list" });
  });
});
