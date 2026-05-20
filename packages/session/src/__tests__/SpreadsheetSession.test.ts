import { beforeEach, describe, expect, it } from "vitest";
import type { CellValue } from "@msheet/core/types";
import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import { SpreadsheetEngine } from "@msheet/workbook";
import {
  materializeFormulaResult,
  type FormulaResult,
} from "@msheet/formula/reference-value";
import { SpreadsheetSession } from "../SpreadsheetSession";
import {
  DISPLAY_FORMAT_PERCENT_VALUE,
  getCurrencyDisplayFormatValue,
} from "../display-format-menu";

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

  it("dispatches editor command descriptors through the editor facet", () => {
    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.editor.dispatch({
      kind: "startEditing",
      initialValue: "draft",
    })).toEqual({ handled: true });
    expect(session.getState()).toMatchObject({
      editingCell: { row: 0, col: 0 },
      editValue: "draft",
      editorSelectionStart: 5,
      editorSelectionEnd: 5,
      clipboardOverlayVisible: false,
    });

    expect(session.editor.dispatch({
      kind: "updateEditValue",
      value: "draft text",
      selectionStart: 5,
      selectionEnd: 10,
    })).toEqual({ handled: true });
    expect(session.getState()).toMatchObject({
      editValue: "draft text",
      editorSelectionStart: 5,
      editorSelectionEnd: 10,
      formulaAutocompleteIndex: 0,
    });

    expect(session.editor.dispatch({
      kind: "setEditorSelection",
      start: 5,
      end: 10,
    })).toEqual({ handled: false });

    expect(session.editor.dispatch({
      kind: "setFormulaSignatureOptionIndex",
      index: 3,
    })).toEqual({ handled: true });
    expect(session.getState()).toMatchObject({
      formulaAutocompleteIndex: -1,
      formulaSignatureOptionIndex: 3,
    });

    expect(session.editor.dispatch({ kind: "commitEdit" })).toEqual({
      handled: true,
    });
    expect(cellValue(engine, session, 0, 0)).toBe("draft text");
    expect(session.editor.dispatch({ kind: "commitEdit" })).toEqual({
      handled: false,
    });
    expect(session.editor.dispatch({
      kind: "applyFormulaAutocomplete",
      index: "0",
    })).toEqual({ handled: false });
  });

  it("keeps legacy editor command dispatch delegated to the editor facet", () => {
    expect(session.dispatchEditorCommand({
      kind: "startEditing",
      initialValue: "=SU",
    })).toEqual({ handled: true });

    expect(session.editor.getFormulaAssistState()).toEqual({
      autocompleteIndex: -1,
      signatureOptionIndex: -1,
    });

    session.editor.setEditorSelection(3, 3);
    session.editor.setFormulaAutocompleteIndex(0);

    expect(session.editor.getFormulaAssistModel().autocomplete.result?.suggestions[0])
      .toMatchObject({ label: "SUM" });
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

    expect(model.freeze).toMatchObject({
      enabled: true,
      frozenColumns: 2,
      frozenRows: 3,
      hasFrozenPanes: true,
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

  it("dispatches toolbar settings command descriptors", () => {
    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.dispatchToolbarSettingsCommand({
      kind: "setToolbarSettings",
      settings: {
        currencySymbol: "€",
        dateOrderPreference: "dmy",
        decimalSeparator: ",",
        functionLanguage: "fr",
        locale: "fr-FR",
        thousandsSeparator: " ",
      },
    })).toBe(true);

    expect(session.getToolbarActionsViewModel().settings.settings).toEqual({
      currencySymbol: "€",
      dateOrderPreference: "dmy",
      decimalSeparator: ",",
      functionLanguage: "fr",
      locale: "fr-FR",
      thousandsSeparator: " ",
    });
    expect(session.getState().clipboardOverlayVisible).toBe(false);
    expect(session.dispatchToolbarSettingsCommand({
      kind: "setToolbarSettings",
      settings: { functionLanguage: "es" },
    })).toBe(false);
    expect(session.dispatchToolbarSettingsCommand({
      kind: "setToolbarSettings",
      settings: {},
    })).toBe(false);
  });

  it("exposes toolbar read models and command dispatch through the toolbar facet", () => {
    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.toolbar.getActionsModel().settings.settings).toEqual(
      session.getToolbarActionsViewModel().settings.settings,
    );
    expect(session.toolbar.dispatchSettingsCommand({
      kind: "setToolbarSettings",
      settings: { currencySymbol: "€" },
    })).toBe(true);
    expect(session.toolbar.getSettings().currencySymbol).toBe("€");
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.toolbar.dispatchFormattingCommand({
      kind: "toggleTextStyle",
      style: "bold",
    })).toBe(true);
    expect(session.toolbar.getFormattingModel().formatting.activeCellFormat?.bold).toBe(true);
    expect(session.toolbar.dispatch({ kind: "notToolbar" })).toBe(false);
  });

  it("derives and dispatches toolbar freeze-pane command descriptors", () => {
    let freeze = session.getToolbarActionsViewModel().freeze;

    expect(freeze).toMatchObject({
      enabled: true,
      frozenColumns: 0,
      frozenRows: 0,
      hasFrozenPanes: false,
    });
    expect(freeze.options).toEqual([
      {
        active: false,
        command: { kind: "freezePanesAtActiveCell" },
        enabled: true,
        id: "freeze-panes",
      },
      {
        active: false,
        command: { kind: "freezeTopRow" },
        enabled: true,
        id: "freeze-top-row",
      },
      {
        active: false,
        command: { kind: "freezeFirstColumn" },
        enabled: true,
        id: "freeze-first-column",
      },
      {
        active: false,
        command: { kind: "unfreezePanes" },
        enabled: false,
        id: "unfreeze",
      },
    ]);

    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    const freezeTopRowCommand = freeze.options.find((option) => option.id === "freeze-top-row")?.command;
    expect(freezeTopRowCommand).toEqual({ kind: "freezeTopRow" });
    expect(session.dispatchToolbarFreezePaneCommand(freezeTopRowCommand)).toBe(true);
    expect(engine.getState().sheets[activeSheetId(session)]).toMatchObject({
      frozenColumns: 0,
      frozenRows: 1,
    });
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    freeze = session.getToolbarActionsViewModel().freeze;
    expect(freeze).toMatchObject({
      frozenColumns: 0,
      frozenRows: 1,
      hasFrozenPanes: true,
    });
    expect(freeze.options.find((option) => option.id === "freeze-top-row")).toMatchObject({
      active: true,
      enabled: true,
    });
    expect(freeze.options.find((option) => option.id === "unfreeze")).toMatchObject({
      active: false,
      enabled: true,
      command: { kind: "unfreezePanes" },
    });

    expect(session.dispatchToolbarFreezePaneCommand({ kind: "notToolbarFreeze" })).toBe(false);

    session.startEditing();
    freeze = session.getToolbarActionsViewModel().freeze;
    expect(freeze.enabled).toBe(false);
    expect(freeze.options.every((option) => !option.enabled)).toBe(true);
    expect(session.dispatchToolbarFreezePaneCommand({ kind: "unfreezePanes" })).toBe(false);
    expect(engine.getState().sheets[activeSheetId(session)]).toMatchObject({
      frozenColumns: 0,
      frozenRows: 1,
    });
  });

  it("derives and dispatches toolbar clear command descriptors", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "42");
    session.formatSelectedCells({ bold: true });

    const clear = session.getToolbarActionsViewModel().clear;

    expect(clear).toEqual({
      enabled: true,
      options: [
        {
          command: { kind: "clearContent" },
          enabled: true,
          id: "content",
        },
        {
          command: { kind: "clearFormatting" },
          enabled: true,
          id: "formatting",
        },
        {
          command: { kind: "clearAll" },
          enabled: true,
          id: "all",
        },
      ],
      primary: {
        command: { kind: "clearFormatting" },
        enabled: true,
        id: "formatting",
      },
    });

    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);
    expect(session.dispatchToolbarClearCommand(clear.options[0].command)).toBe(true);
    expect(cellValue(engine, session, 0, 0)).toBeNull();
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.dispatchToolbarClearCommand({ kind: "notClear" })).toBe(false);

    session.startEditing();
    const editingClear = session.getToolbarActionsViewModel().clear;
    expect(editingClear.enabled).toBe(false);
    expect(editingClear.options.every((option) => !option.enabled)).toBe(true);
    expect(session.dispatchToolbarClearCommand({ kind: "clearAll" })).toBe(false);
  });

  it("derives and dispatches toolbar range-filter command descriptors", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Name");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "North");
    engine.setCellInput(sheetId, 1, 1, "42");
    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });

    let filter = session.getToolbarActionsViewModel().filter;
    expect(filter).toEqual({
      canClearFilters: false,
      canCreateFilter: true,
      primary: {
        active: false,
        command: { kind: "createRangeFilterFromSelection" },
        enabled: true,
        state: "createFilter",
      },
    });

    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);
    expect(session.filters.dispatchToolbarCommand(filter.primary.command)).toBe(true);
    expect(session.filters.canClearRangeFilters()).toBe(true);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    filter = session.getToolbarActionsViewModel().filter;
    expect(filter.primary).toEqual({
      active: true,
      command: { kind: "clearRangeFilters" },
      enabled: true,
      state: "clearFilter",
    });
    expect(session.filters.dispatchToolbarCommand(filter.primary.command)).toBe(true);
    expect(session.filters.canClearRangeFilters()).toBe(false);

    expect(session.filters.dispatchToolbarCommand({ kind: "notFilter" })).toBe(false);

    session.startEditing();
    filter = session.getToolbarActionsViewModel().filter;
    expect(filter.primary).toMatchObject({
      enabled: false,
      state: "editingUnavailable",
    });
    expect(session.filters.dispatchToolbarCommand({
      kind: "createRangeFilterFromSelection",
    })).toBe(false);
  });

  it("dispatches create-table command descriptors", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Name");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "North");
    engine.setCellInput(sheetId, 1, 1, "42");
    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    const result = session.tables.dispatchCreateCommand({
      kind: "createTableFromReference",
      reference: "A1:B2",
      hasHeaders: true,
    });
    expect(result.ok).toBe(true);
    expect(result.ok ? result.table.hasHeaders : false).toBe(true);
    expect(Object.values(engine.getState().tables)).toHaveLength(1);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.tables.dispatchCreateCommand({
      kind: "createTableFromReference",
      reference: "",
      hasHeaders: true,
    })).toEqual({ ok: false, code: "empty" });
    expect(session.tables.dispatchCreateCommand({
      kind: "createTableFromReference",
      reference: "A1:B2",
      hasHeaders: "yes",
    })).toEqual({ ok: false, code: "invalidReference" });
  });

  it("dispatches table-structure command descriptors", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Name");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "North");
    engine.setCellInput(sheetId, 1, 1, "42");
    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    const createdTable = session.tables.createFromSelection({ name: "SalesData" });
    expect(createdTable).not.toBeNull();

    session.copy();
    expect(session.tables.dispatchStructureCommand({
      kind: "resizeTable",
      tableId: createdTable!.id,
      bounds: {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 2, col: 1 },
      },
    })?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 2, col: 1 },
    });
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.tables.setTotalRow(createdTable!.id, true)).not.toBeNull();
    session.copy();
    expect(session.tables.dispatchStructureCommand({
      kind: "setTableColumnTotal",
      tableId: createdTable!.id,
      columnIdOrIndex: 1,
      totalFunction: "sum",
    })).not.toBeNull();
    expect(engine.getCellData(sheetId, 3, 1)?.input).toBe("=SUBTOTAL(109,[Amount])");
    expect(session.getState().clipboardOverlayVisible).toBe(false);
  });

  it("derives and dispatches toolbar table style command descriptors", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Name");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "North");
    engine.setCellInput(sheetId, 1, 1, "42");
    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    const createdTable = session.tables.createFromSelection({ name: "SalesData" });

    let tableModel = session.getToolbarActionsViewModel().table;
    expect(tableModel.activeTable?.id).toBe(createdTable?.id);
    expect(tableModel.convertToRangeCommand).toEqual({
      kind: "removeTable",
      tableId: createdTable?.id,
    });
    const convertToRangeCommand = tableModel.convertToRangeCommand;
    expect(tableModel.styleOptions?.options).toEqual([
      {
        checked: true,
        command: {
          kind: "setTableStyleOption",
          option: "showHeaderRow",
          tableId: createdTable?.id,
          value: false,
        },
        enabled: true,
        id: "headerRow",
      },
      {
        checked: false,
        command: {
          kind: "setTableTotalRow",
          tableId: createdTable?.id,
          value: true,
        },
        enabled: true,
        id: "totalRow",
      },
      {
        checked: true,
        command: {
          kind: "setTableStyleOption",
          option: "bandedRows",
          tableId: createdTable?.id,
          value: false,
        },
        enabled: true,
        id: "bandedRows",
      },
      {
        checked: false,
        command: {
          kind: "setTableStyleOption",
          option: "bandedColumns",
          tableId: createdTable?.id,
          value: true,
        },
        enabled: true,
        id: "bandedColumns",
      },
      {
        checked: false,
        command: {
          kind: "setTableStyleOption",
          option: "firstColumn",
          tableId: createdTable?.id,
          value: true,
        },
        enabled: true,
        id: "firstColumn",
      },
      {
        checked: false,
        command: {
          kind: "setTableStyleOption",
          option: "lastColumn",
          tableId: createdTable?.id,
          value: true,
        },
        enabled: true,
        id: "lastColumn",
      },
      {
        checked: true,
        command: {
          kind: "setTableStyleOption",
          option: "showFilterButtons",
          tableId: createdTable?.id,
          value: false,
        },
        enabled: true,
        id: "filterButton",
      },
    ]);

    const bandedColumns = tableModel.styleOptions?.options.find((option) => option.id === "bandedColumns");
    const totalRow = tableModel.styleOptions?.options.find((option) => option.id === "totalRow");
    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);
    expect(session.tables.dispatchToolbarCommand(bandedColumns?.command)).toBe(true);
    expect(session.tables.dispatchToolbarCommand(totalRow?.command)).toBe(true);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    tableModel = session.getToolbarActionsViewModel().table;
    expect(tableModel.activeTable?.showTotals).toBe(true);
    expect(tableModel.styleOptions?.options.find((option) => option.id === "bandedColumns")).toMatchObject({
      checked: true,
      command: {
        kind: "setTableStyleOption",
        option: "bandedColumns",
        tableId: createdTable?.id,
        value: false,
      },
    });

    const headerRow = tableModel.styleOptions?.options.find((option) => option.id === "headerRow");
    expect(session.tables.dispatchToolbarCommand(headerRow?.command)).toBe(true);
    expect(engine.getState().tables[createdTable!.id]?.style?.showHeaderRow).toBe(false);

    expect(session.tables.dispatchToolbarCommand({
      kind: "setTableStyleOption",
      option: "unknown",
      tableId: createdTable?.id ?? "",
      value: true,
    })).toBe(false);

    expect(session.tables.dispatchToolbarCommand(convertToRangeCommand)).toBe(true);
    expect(engine.getState().tables[createdTable!.id]).toBeUndefined();
  });

  it("dispatches toolbar table dialog command descriptors", () => {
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
    engine.setCellInput(sheetId, 3, 0, "Tea");
    engine.setCellInput(sheetId, 3, 1, "2");
    engine.setCellInput(sheetId, 3, 2, "9");
    engine.setCellInput(sheetId, 4, 0, "Mint");
    engine.setCellInput(sheetId, 4, 1, "4");
    engine.setCellInput(sheetId, 4, 2, "11");
    session.setSelection({ row: 0, col: 0 }, { row: 4, col: 2 });
    const createdTable = session.tables.createFromSelection({ name: "SalesData" });
    expect(createdTable).toBeTruthy();

    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);
    expect(session.tables.dispatchToolbarCommand({
      kind: "renameTable",
      tableId: createdTable!.id,
      name: "SalesByProduct",
    })).toBe(true);
    expect(engine.getState().tables[createdTable!.id]?.name).toBe("SalesByProduct");
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.tables.dispatchToolbarCommand({
      kind: "renameTable",
      tableId: createdTable!.id,
      name: "A1",
    })).toBe(false);
    expect(engine.getState().tables[createdTable!.id]?.name).toBe("SalesByProduct");

    expect(session.tables.dispatchToolbarCommand({
      kind: "removeTableDuplicates",
      tableId: createdTable!.id,
      columnIndexes: [0, 1],
    })).toBe(true);
    expect(engine.getState().tables[createdTable!.id]?.range.end.row).toBe(3);
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Mint");

    expect(session.tables.dispatchToolbarCommand({
      kind: "sortTableByColumns",
      tableId: createdTable!.id,
      sortKeys: [{ columnIndex: 0, order: "asc" }],
    })).toBe(true);
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Coffee");
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Mint");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Tea");

    expect(session.tables.dispatchToolbarCommand({
      kind: "removeTableDuplicates",
      tableId: createdTable!.id,
      columnIndexes: [-1],
    })).toBe(false);
    expect(session.tables.dispatchToolbarCommand({
      kind: "sortTableByColumns",
      tableId: createdTable!.id,
      sortKeys: [{ columnIndex: -1, order: "asc" }],
    })).toBe(false);
  });

  it("derives and dispatches toolbar merge command descriptors", () => {
    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    let merge = session.getToolbarActionsViewModel().merge;

    expect(merge.primary).toEqual({
      active: false,
      command: { kind: "mergeSelection", mode: "all" },
      enabled: true,
      state: "selectedCells",
    });
    expect(merge.menu).toEqual({
      enabled: true,
      state: "available",
    });
    expect(merge.options).toEqual([
      {
        command: { kind: "mergeSelection", mode: "all" },
        enabled: true,
        mode: "all",
      },
      {
        command: { kind: "mergeSelection", mode: "horizontal" },
        enabled: true,
        mode: "horizontal",
      },
      {
        command: { kind: "mergeSelection", mode: "vertical" },
        enabled: true,
        mode: "vertical",
      },
    ]);

    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);
    expect(session.dispatchToolbarMergeCommand(merge.primary.command)).toBe(true);
    expect(session.hasMergeInSelection()).toBe(true);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    merge = session.getToolbarActionsViewModel().merge;
    expect(merge.primary).toEqual({
      active: true,
      command: { kind: "splitSelection" },
      enabled: true,
      state: "splitSelection",
    });
    expect(session.dispatchToolbarMergeCommand(merge.primary.command)).toBe(true);
    expect(session.hasMergeInSelection()).toBe(false);

    expect(session.dispatchToolbarMergeCommand({ kind: "mergeSelection", mode: "diagonal" })).toBe(false);

    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    session.startEditing();
    merge = session.getToolbarActionsViewModel().merge;
    expect(merge.primary).toMatchObject({
      enabled: false,
      state: "editingUnavailable",
    });
    expect(merge.menu).toEqual({
      enabled: false,
      state: "editingUnavailable",
    });
    expect(merge.options.every((option) => !option.enabled)).toBe(true);
    expect(session.dispatchToolbarMergeCommand({ kind: "mergeSelection", mode: "all" })).toBe(false);
    expect(session.hasMergeInSelection()).toBe(false);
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
      resolvedCurrencySymbol: "€",
      thousandsSeparator: " ",
    });
    expect(model.formatting.displayFormatShortcuts).toEqual([
      {
        active: false,
        command: {
          kind: "setDisplayFormat",
          displayFormat: getCurrencyDisplayFormatValue("€"),
        },
        enabled: true,
        id: "currency",
      },
      {
        active: false,
        command: {
          kind: "setDisplayFormat",
          displayFormat: DISPLAY_FORMAT_PERCENT_VALUE,
        },
        enabled: true,
        id: "percent",
      },
      {
        active: false,
        command: {
          kind: "stepDisplayFormatDecimalPlaces",
          delta: -1,
        },
        enabled: true,
        id: "decreaseDecimalPlaces",
      },
      {
        active: false,
        command: {
          kind: "stepDisplayFormatDecimalPlaces",
          delta: 1,
        },
        enabled: true,
        id: "increaseDecimalPlaces",
      },
    ]);
    expect(model.formatting.textStyles).toEqual([
      {
        active: false,
        command: { kind: "toggleTextStyle", style: "bold" },
        enabled: true,
        style: "bold",
      },
      {
        active: false,
        command: { kind: "toggleTextStyle", style: "italic" },
        enabled: true,
        style: "italic",
      },
      {
        active: false,
        command: { kind: "toggleTextStyle", style: "underline" },
        enabled: true,
        style: "underline",
      },
      {
        active: false,
        command: { kind: "toggleTextStyle", style: "strikethrough" },
        enabled: true,
        style: "strikethrough",
      },
    ]);
    expect(model.formatting.activeCellData?.format).toMatchObject({
      displayFormat: "#,##0.00",
      fontFamily: "Georgia, serif",
      fontSize: 18,
      textColor: "#123456",
      wrapStyle: "wrap",
    });
  });

  it("dispatches custom color command descriptors", () => {
    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.dispatchCustomColorCommand({
      kind: "rememberCustomColor",
      color: "#ABCDEF",
    })).toBe(true);

    expect(session.getToolbarFormattingViewModel().formatting.customColors).toEqual([
      "#abcdef",
    ]);
    expect(session.getState().clipboardOverlayVisible).toBe(false);
    expect(session.dispatchCustomColorCommand({
      kind: "rememberCustomColor",
      color: 123,
    })).toBe(false);
  });

  it("dispatches toolbar text-style command descriptors", () => {
    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    const bold = session.getToolbarFormattingViewModel()
      .formatting
      .textStyles
      .find((option) => option.style === "bold");
    expect(bold).toMatchObject({
      active: false,
      command: { kind: "toggleTextStyle", style: "bold" },
      enabled: true,
    });

    expect(session.dispatchToolbarFormattingCommand(bold?.command)).toBe(true);
    expect(session.getToolbarFormattingViewModel().formatting.textStyles[0]).toMatchObject({
      active: true,
      style: "bold",
    });
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.dispatchToolbarFormattingCommand({ kind: "toggleTextStyle", style: "outline" })).toBe(false);
  });

  it("derives and dispatches toolbar display-format shortcut descriptors", () => {
    session.setSettings({
      currencySymbol: "€",
      locale: "fr-FR",
    });
    session.copy();

    let formatting = session.getToolbarFormattingViewModel().formatting;
    const currency = formatting.displayFormatShortcuts.find((option) => option.id === "currency");
    const percent = formatting.displayFormatShortcuts.find((option) => option.id === "percent");
    const increaseDecimalPlaces = formatting.displayFormatShortcuts
      .find((option) => option.id === "increaseDecimalPlaces");

    expect(currency).toMatchObject({
      active: false,
      command: {
        kind: "setDisplayFormat",
        displayFormat: getCurrencyDisplayFormatValue("€"),
      },
      enabled: true,
    });
    expect(percent).toMatchObject({
      active: false,
      command: {
        kind: "setDisplayFormat",
        displayFormat: DISPLAY_FORMAT_PERCENT_VALUE,
      },
      enabled: true,
    });

    expect(session.dispatchToolbarFormattingCommand(currency?.command)).toBe(true);
    formatting = session.getToolbarFormattingViewModel().formatting;
    expect(formatting.currentDisplayFormat).toBe(getCurrencyDisplayFormatValue("€"));
    expect(formatting.displayFormatShortcuts.find((option) => option.id === "currency")?.active).toBe(true);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.dispatchToolbarFormattingCommand(percent?.command)).toBe(true);
    formatting = session.getToolbarFormattingViewModel().formatting;
    expect(formatting.currentDisplayFormat).toBe(DISPLAY_FORMAT_PERCENT_VALUE);
    expect(formatting.displayFormatShortcuts.find((option) => option.id === "percent")?.active).toBe(true);

    expect(session.dispatchToolbarFormattingCommand(increaseDecimalPlaces?.command)).toBe(true);
    expect(session.getToolbarFormattingViewModel().formatting.currentDisplayFormat).toBe("0.000%");

    expect(session.dispatchToolbarFormattingCommand({ kind: "stepDisplayFormatDecimalPlaces", delta: 0 })).toBe(false);
    expect(session.dispatchToolbarFormattingCommand({ kind: "setDisplayFormat", displayFormat: 12 })).toBe(false);
  });

  it("dispatches typed toolbar format value command descriptors", () => {
    expect(session.dispatchToolbarFormattingCommand({
      kind: "setTextColor",
      color: "#123456",
    })).toBe(true);
    expect(session.dispatchToolbarFormattingCommand({
      kind: "setBackgroundColor",
      color: "#abcdef",
    })).toBe(true);
    expect(session.dispatchToolbarFormattingCommand({
      kind: "setFontFamily",
      fontFamily: "Georgia, serif",
    })).toBe(true);
    expect(session.dispatchToolbarFormattingCommand({
      kind: "setFontSize",
      fontSize: 18,
    })).toBe(true);

    expect(session.getToolbarFormattingViewModel().formatting.activeCellFormat).toMatchObject({
      bgColor: "#abcdef",
      fontFamily: "Georgia, serif",
      fontSize: 18,
      textColor: "#123456",
    });

    expect(session.dispatchToolbarFormattingCommand({
      kind: "setFontSize",
      fontSize: undefined,
    })).toBe(true);
    expect(session.getToolbarFormattingViewModel().formatting.activeCellFormat?.fontSize)
      .toBeUndefined();

    expect(session.dispatchToolbarFormattingCommand({ kind: "setFontSize", fontSize: "18" })).toBe(false);
    expect(session.dispatchToolbarFormattingCommand({ kind: "setTextColor", color: 123 })).toBe(false);
  });

  it("dispatches toolbar border command descriptors", () => {
    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.dispatchToolbarBorderCommand({
      kind: "setNextBorderColor",
      color: "#123456",
    })).toBe(true);
    expect(session.dispatchToolbarBorderCommand({
      kind: "setNextBorderWidth",
      width: 2,
    })).toBe(true);
    expect(session.dispatchToolbarBorderCommand({
      kind: "setNextBorderLineStyle",
      lineStyle: "dashed",
    })).toBe(true);

    expect(session.getToolbarFormattingViewModel().border).toMatchObject({
      nextBorderColor: "#123456",
      nextBorderLineStyle: "dashed",
      nextBorderWidth: 2,
    });
    expect(session.dispatchToolbarBorderCommand({
      kind: "applyBorderPreset",
      preset: "outer",
    })).toBe(true);
    expect(session.hasBorderInSelection()).toBe(true);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.dispatchToolbarBorderCommand({
      kind: "setNextBorderLineStyle",
      lineStyle: "wavy",
    })).toBe(false);
    expect(session.dispatchToolbarBorderCommand({
      kind: "setNextBorderWidth",
      width: Number.NaN,
    })).toBe(false);
    expect(session.dispatchToolbarBorderCommand({
      kind: "applyBorderPreset",
      preset: "diagonal",
    })).toBe(false);
  });

  it("derives and dispatches toolbar alignment and wrapping command descriptors", () => {
    let formatting = session.getToolbarFormattingViewModel().formatting;

    expect(formatting.horizontalAligns).toEqual([
      {
        active: false,
        align: "left",
        command: { kind: "setHorizontalAlign", align: "left" },
        enabled: true,
      },
      {
        active: false,
        align: "center",
        command: { kind: "setHorizontalAlign", align: "center" },
        enabled: true,
      },
      {
        active: false,
        align: "right",
        command: { kind: "setHorizontalAlign", align: "right" },
        enabled: true,
      },
    ]);
    expect(formatting.verticalAligns).toEqual([
      {
        active: false,
        command: { kind: "setVerticalAlign", verticalAlign: "top" },
        enabled: true,
        verticalAlign: "top",
      },
      {
        active: false,
        command: { kind: "setVerticalAlign", verticalAlign: "middle" },
        enabled: true,
        verticalAlign: "middle",
      },
      {
        active: false,
        command: { kind: "setVerticalAlign", verticalAlign: "bottom" },
        enabled: true,
        verticalAlign: "bottom",
      },
    ]);
    expect(formatting.wrapStyles).toEqual([
      {
        active: true,
        command: { kind: "setWrapStyle", wrapStyle: "overflow" },
        enabled: true,
        wrapStyle: "overflow",
      },
      {
        active: false,
        command: { kind: "setWrapStyle", wrapStyle: "wrap" },
        enabled: true,
        wrapStyle: "wrap",
      },
      {
        active: false,
        command: { kind: "setWrapStyle", wrapStyle: "clip" },
        enabled: true,
        wrapStyle: "clip",
      },
    ]);

    const center = formatting.horizontalAligns.find((option) => option.align === "center");
    const bottom = formatting.verticalAligns.find((option) => option.verticalAlign === "bottom");
    const wrap = formatting.wrapStyles.find((option) => option.wrapStyle === "wrap");
    expect(session.dispatchToolbarFormattingCommand(center?.command)).toBe(true);
    expect(session.dispatchToolbarFormattingCommand(bottom?.command)).toBe(true);
    expect(session.dispatchToolbarFormattingCommand(wrap?.command)).toBe(true);

    formatting = session.getToolbarFormattingViewModel().formatting;
    expect(formatting.activeCellFormat).toMatchObject({
      align: "center",
      verticalAlign: "bottom",
      wrapStyle: "wrap",
    });
    expect(formatting.horizontalAligns.find((option) => option.align === "center")?.active).toBe(true);
    expect(formatting.verticalAligns.find((option) => option.verticalAlign === "bottom")?.active).toBe(true);
    expect(formatting.wrapStyles.find((option) => option.wrapStyle === "wrap")?.active).toBe(true);

    expect(session.dispatchToolbarFormattingCommand({ kind: "setWrapStyle", wrapStyle: "balance" })).toBe(false);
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

  it("dispatches toolbar history and clipboard command descriptors", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "A");

    session.setActiveCell({ row: 0, col: 0 });
    expect(session.dispatchToolbarHistoryClipboardCommand({ kind: "copy" })).toEqual({
      clipboardText: "A",
      handled: true,
    });
    expect(session.getState()).toMatchObject({
      clipboardMode: "copy",
      clipboardOverlayVisible: true,
    });

    session.setActiveCell({ row: 1, col: 0 });
    expect(session.dispatchToolbarHistoryClipboardCommand({ kind: "paste" })).toEqual({
      handled: true,
    });
    expect(cellValue(engine, session, 1, 0)).toBe("A");
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    session.setActiveCell({ row: 2, col: 0 });
    expect(session.dispatchToolbarHistoryClipboardCommand({
      kind: "pasteText",
      text: "B",
    })).toEqual({ handled: true });
    expect(cellValue(engine, session, 2, 0)).toBe("B");

    expect(session.dispatchToolbarHistoryClipboardCommand({ kind: "undo" })).toEqual({
      handled: true,
    });
    expect(cellValue(engine, session, 2, 0)).toBeNull();
    expect(session.dispatchToolbarHistoryClipboardCommand({ kind: "redo" })).toEqual({
      handled: true,
    });
    expect(cellValue(engine, session, 2, 0)).toBe("B");

    session.startEditing("=");
    expect(session.dispatchToolbarHistoryClipboardCommand({ kind: "copy" })).toEqual({
      handled: false,
    });
    expect(session.dispatchToolbarHistoryClipboardCommand({
      kind: "pasteSpecial",
      mode: "unsupported",
    })).toEqual({ handled: false });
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

  it("dispatches sheet tab command descriptors", () => {
    const firstSheetId = activeSheetId(session);
    expect(session.getSheetTabsViewModel()).toEqual({
      activeSheetId: firstSheetId,
      sheetTabs: [
        {
          id: firstSheetId,
          name: "Sheet1",
        },
      ],
    });
    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.dispatchSheetTabCommand({ kind: "addSheet" })).toBe(true);
    const secondSheetId = activeSheetId(session);
    expect(secondSheetId).not.toBe(firstSheetId);
    expect(session.getSheetTabsViewModel()).toEqual({
      activeSheetId: secondSheetId,
      sheetTabs: [
        {
          id: firstSheetId,
          name: "Sheet1",
        },
        {
          id: secondSheetId,
          name: "Sheet2",
        },
      ],
    });
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.dispatchSheetTabCommand({
      kind: "renameSheet",
      sheetId: secondSheetId,
      name: "Input",
    })).toBe(true);
    expect(engine.getSheet(secondSheetId)?.name).toBe("Input");
    expect(session.getSheetTabsViewModel().sheetTabs[1]).toEqual({
      id: secondSheetId,
      name: "Input",
    });

    expect(session.dispatchSheetTabCommand({
      kind: "setActiveSheet",
      sheetId: firstSheetId,
    })).toBe(true);
    expect(activeSheetId(session)).toBe(firstSheetId);

    session.copy();
    expect(session.dispatchSheetTabCommand({
      kind: "removeSheet",
      sheetId: secondSheetId,
    })).toBe(true);
    expect(engine.getSheet(secondSheetId)).toBeUndefined();
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.dispatchSheetTabCommand({
      kind: "setActiveSheet",
      sheetId: secondSheetId,
    })).toBe(false);
    expect(session.dispatchSheetTabCommand({
      kind: "renameSheet",
      sheetId: firstSheetId,
      name: 42,
    })).toBe(false);
  });

  it("dispatches Go To command descriptors", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 4, 2, "target");
    expect(session.goTo.getDialogModel()).toEqual({
      namedRangeNames: [],
      recentTargets: [],
    });
    session.setSelection({ row: 1, col: 1 }, { row: 1, col: 1 });
    expect(session.defineNamedRange("Revenue")).toBe(true);
    session.setSelection({ row: 2, col: 2 }, { row: 2, col: 2 });
    expect(session.defineNamedRange("Budget")).toBe(true);
    expect(session.goTo.getDialogModel()).toEqual({
      namedRangeNames: ["Budget", "Revenue"],
      recentTargets: [],
    });
    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.goTo.dispatch({
      kind: "goTo",
      target: "C5",
    })).toMatchObject({ ok: true });
    expect(session.getState().selection).toMatchObject({
      activeCell: { row: 4, col: 2 },
      ranges: [{ start: { row: 4, col: 2 }, end: { row: 4, col: 2 } }],
    });
    expect(session.goTo.getDialogModel().recentTargets).toEqual(["C5"]);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    session.setActiveCell({ row: 0, col: 0 });
    expect(session.goTo.dispatch({
      kind: "goToSpecial",
      specialKind: "lastCell",
    })).toMatchObject({ ok: true });
    expect(session.getState().selection.activeCell).toEqual({ row: 4, col: 2 });
    expect(session.goTo.getDialogModel().recentTargets).toEqual(["C5"]);

    expect(session.goTo.dispatch({
      kind: "goToSpecial",
      specialKind: "comments",
    })).toEqual({ ok: false, code: "invalidReference" });
    expect(session.goTo.dispatch({
      kind: "goTo",
      target: 123,
    })).toEqual({ ok: false, code: "invalidReference" });
  });

  it("dispatches name-box command descriptors", () => {
    const sheetId = activeSheetId(session);
    session.setSelection({ row: 1, col: 1 }, { row: 2, col: 2 });
    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.goTo.dispatchNameBoxCommand({
      kind: "commitNameBoxValue",
      value: " Budget ",
    })).toEqual({ ok: true, mode: "defineNamedRange" });
    expect(engine.getNamedRange("Budget")).toMatchObject({
      sheetId,
      start: { row: 1, col: 1 },
      end: { row: 2, col: 2 },
    });
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    session.copy();
    expect(session.goTo.dispatchNameBoxCommand({
      kind: "commitNameBoxValue",
      value: "Budget",
    })).toEqual({ ok: true, mode: "noop" });
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.goTo.dispatchNameBoxCommand({
      kind: "commitNameBoxValue",
      value: "D4",
    })).toEqual({ ok: true, mode: "goTo" });
    expect(session.getState().selection).toMatchObject({
      activeCell: { row: 3, col: 3 },
      ranges: [{ start: { row: 3, col: 3 }, end: { row: 3, col: 3 } }],
    });
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.goTo.dispatchNameBoxCommand({
      kind: "commitNameBoxValue",
      value: "1 invalid",
    })).toEqual({ ok: false, code: "unknownName" });
    expect(session.goTo.dispatchNameBoxCommand({
      kind: "commitNameBoxValue",
      value: 123,
    })).toEqual({ ok: false, code: "invalidReference" });
  });

  it("dispatches Find dialog command descriptors", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "old");
    engine.setCellInput(sheetId, 1, 0, "old");
    session.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.find.dispatch({
      kind: "findAll",
      options: { query: "old" },
    })).toHaveLength(2);
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.find.dispatch({
      kind: "findNext",
      options: { query: "old" },
    })).toMatchObject({
      ok: true,
      match: { row: 1, col: 0 },
    });
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    session.copy();
    expect(session.find.dispatch({
      kind: "replaceAll",
      options: { query: "old", replacement: "new" },
    })).toEqual({
      ok: true,
      replacementCount: 2,
    });
    expect(session.getState().clipboardOverlayVisible).toBe(false);
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("new");
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("new");

    session.copy();
    const [firstMatch] = session.find.dispatch({
      kind: "findAll",
      options: { query: "new" },
    });
    expect(firstMatch).toBeDefined();
    expect(session.find.dispatch({
      kind: "selectFindMatch",
      match: firstMatch!,
    })).toBe(true);
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(session.getState().clipboardOverlayVisible).toBe(false);
  });

  it("dispatches conditional-format rule command descriptors through the conditional formats facet", () => {
    const sheetId = activeSheetId(session);
    session.copy();
    expect(session.conditionalFormats.dispatchRuleCommand({
      kind: "addGreaterThanConditionalFormatRule",
      value: 10,
      format: { bgColor: "#fce8e6" },
    })).toBe(true);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    const rule = engine.getSheet(sheetId)?.conditionalFormats?.[0];
    expect(rule).toBeDefined();

    session.copy();
    expect(session.conditionalFormats.dispatchRuleCommand({
      kind: "updateGreaterThanConditionalFormatRule",
      ruleId: rule!.id,
      value: 20,
      format: { textColor: "#0b8043" },
    })).toBe(true);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    session.copy();
    expect(session.conditionalFormats.dispatchRuleCommand({
      kind: "duplicateConditionalFormatRule",
      ruleId: rule!.id,
    })).toBe(true);
    expect(engine.getSheet(sheetId)?.conditionalFormats).toHaveLength(2);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    session.copy();
    expect(session.conditionalFormats.dispatchRuleCommand({
      kind: "moveConditionalFormatRule",
      ruleId: rule!.id,
      direction: "down",
    })).toBe(true);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    session.copy();
    expect(session.conditionalFormats.dispatchRuleCommand({
      kind: "clearAllConditionalFormatRules",
    })).toBe(true);
    expect(engine.getSheet(sheetId)?.conditionalFormats ?? []).toHaveLength(0);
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
