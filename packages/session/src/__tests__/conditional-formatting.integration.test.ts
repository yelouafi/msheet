import { describe, expect, it } from "vitest";
import {
  SpreadsheetEngine,
  type PersistedState,
  type PersistenceAdapter,
} from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";
import {
  type ConditionalFormatEvaluationOptions,
  getEffectiveCellData,
  getEffectiveCellFormat,
} from "@msheet/conditional-formatting";
import type {
  ConditionalFormatCondition,
  ConditionalFormatRelativeDateOperator,
} from "@msheet/core/types";
import { buildDateSerial } from "@msheet/core/temporal";

function createHarness(options: ConstructorParameters<typeof SpreadsheetEngine>[0] = {}) {
  const engine = new SpreadsheetEngine({
    persistence: null,
    rows: 20,
    cols: 10,
    ...options,
  });
  const session = new SpreadsheetSession(engine);
  return { engine, session };
}

function activeSheetId(session: SpreadsheetSession) {
  return session.getState().activeSheetId;
}

function effectiveFormat(
  engine: SpreadsheetEngine,
  session: SpreadsheetSession,
  row: number,
  col: number,
  options: ConditionalFormatEvaluationOptions = {},
) {
  const document = engine.createDocumentSnapshot();
  const sheet = document.sheets[activeSheetId(session)];
  const settings = engine.getSettings();
  return getEffectiveCellFormat(
    sheet,
    { row, col },
    engine.getCellData(activeSheetId(session), row, col)?.format,
    {
      sheets: document.sheets,
      sheetOrder: document.sheetOrder,
      namedRanges: document.namedRanges,
      locale: engine.getLocale(),
      dateOrderPreference: engine.getDateOrderPreference(),
      decimalSeparator: settings.decimalSeparator,
      thousandsSeparator: settings.thousandsSeparator,
      functionRegistry: engine.getFormulaFunctionRegistry(),
      ...options,
    },
  );
}

describe("conditional formatting", () => {
  it("preserves cell and format identity when no conditional format applies", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "4");
    engine.formatCells(sheetId, [{ row: 0, col: 0 }], { bold: true });
    let sheet = engine.createDocumentSnapshot().sheets[sheetId];
    let storedCell = sheet.cells["0,0"];

    expect(getEffectiveCellData(sheet, { row: 0, col: 0 })).toBe(storedCell);
    expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, storedCell?.format)).toBe(
      storedCell?.format,
    );

    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
    expect(session.conditionalFormats.addGreaterThanRule(5, { bgColor: "#fce8e6" })).toBe(true);

    sheet = engine.createDocumentSnapshot().sheets[sheetId];
    storedCell = sheet.cells["0,0"];
    expect(getEffectiveCellData(sheet, { row: 0, col: 0 })).toBe(storedCell);
    expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, storedCell?.format)).toBe(
      storedCell?.format,
    );
  });

  it("applies greater-than formatting without changing stored cell formatting", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "4");
    engine.setCellInput(sheetId, 1, 0, "8");
    engine.formatCells(sheetId, [{ row: 1, col: 0 }], { bold: true });
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });

    const added = session.conditionalFormats.addGreaterThanRule(5, {
      bgColor: "#fce8e6",
      textColor: "#a50e0e",
    });

    expect(added).toBe(true);
    expect(engine.getCellData(sheetId, 1, 0)?.format).toEqual({ bold: true });
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 1, 0)).toMatchObject({
      bold: true,
      bgColor: "#fce8e6",
      textColor: "#a50e0e",
    });
  });

  it("exposes conditionally formatted cell data through the session read model", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "4");
    engine.setCellInput(sheetId, 1, 0, "8");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });

    expect(session.conditionalFormats.addGreaterThanRule(5, {
      bgColor: "#fce8e6",
      textColor: "#a50e0e",
    })).toBe(true);

    expect(session.grid.getEffectiveCellData(0, 0)?.format?.bgColor).toBeUndefined();
    expect(session.grid.getEffectiveCellData(1, 0)?.format).toMatchObject({
      bgColor: "#fce8e6",
      textColor: "#a50e0e",
    });
    const readContext = session.grid.createCellReadContext();
    expect(
      session.grid.getCellReadModel(1, 0, { context: readContext }).cell?.format,
    ).toMatchObject({
      bgColor: "#fce8e6",
      textColor: "#a50e0e",
    });
    expect(engine.getCellData(sheetId, 1, 0)?.format).toBeUndefined();
  });

  it("applies text style fields from conditional format rules", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "8");
    engine.setCellInput(sheetId, 1, 0, "4");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });

    expect(session.conditionalFormats.addGreaterThanRule(5, {
      bold: true,
      italic: true,
      underline: true,
      strikethrough: true,
      fontFamily: "Georgia, serif",
      fontSize: 18,
    })).toBe(true);

    expect(effectiveFormat(engine, session, 0, 0)).toMatchObject({
      bold: true,
      italic: true,
      underline: true,
      strikethrough: true,
      fontFamily: "Georgia, serif",
      fontSize: 18,
    });
    expect(effectiveFormat(engine, session, 1, 0)?.bold).toBeUndefined();
  });

  it("rejects regular conditional format rules without output formatting", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "8");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });

    expect(session.conditionalFormats.addGreaterThanRule(5, {})).toBe(false);
    expect(engine.getState().sheets[sheetId].conditionalFormats ?? []).toEqual([]);
  });

  it("keeps conditional formatting history-aware", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "9");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
    session.conditionalFormats.addGreaterThanRule(5, { bgColor: "#fce8e6" });

    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#fce8e6");
    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getState().sheets[sheetId].conditionalFormats ?? []).toEqual([]);
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBeUndefined();
    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#fce8e6");
  });

  it("stops evaluating later matching rules when stop-if-true is set", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);
    const range = [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }];

    engine.setCellInput(sheetId, 0, 0, "9");

    expect(session.conditionalFormats.addGreaterThanRule(5, {
      textColor: "#0b8043",
    }, range)).toBe(true);
    expect(session.conditionalFormats.addGreaterThanRule(5, {
      bgColor: "#fce8e6",
    }, range, true)).toBe(true);

    const topRuleId = engine.getState().sheets[sheetId].conditionalFormats?.[0]?.id;
    if (!topRuleId) throw new Error("Expected rule id");

    expect(engine.getState().sheets[sheetId].conditionalFormats?.[0]?.stopIfTrue).toBe(true);
    expect(effectiveFormat(engine, session, 0, 0)).toMatchObject({
      bgColor: "#fce8e6",
    });
    expect(effectiveFormat(engine, session, 0, 0)?.textColor).toBeUndefined();

    expect(session.conditionalFormats.updateGreaterThanRule(topRuleId, 5, {
      bgColor: "#fce8e6",
    }, range, false)).toBe(true);
    expect(engine.getState().sheets[sheetId].conditionalFormats?.[0]?.stopIfTrue).toBeUndefined();
    expect(effectiveFormat(engine, session, 0, 0)).toMatchObject({
      bgColor: "#fce8e6",
      textColor: "#0b8043",
    });
  });

  it("evaluates cell-value comparison operators", () => {
    const cases: Array<{
      condition: ConditionalFormatCondition;
      expected: boolean;
      name: string;
    }> = [
      {
        name: "greater than",
        condition: { type: "cellValue", operator: "greaterThan", value: 4 },
        expected: true,
      },
      {
        name: "greater than false",
        condition: { type: "cellValue", operator: "greaterThan", value: 5 },
        expected: false,
      },
      {
        name: "greater than or equal",
        condition: { type: "cellValue", operator: "greaterThanOrEqual", value: 5 },
        expected: true,
      },
      {
        name: "less than",
        condition: { type: "cellValue", operator: "lessThan", value: 6 },
        expected: true,
      },
      {
        name: "less than false",
        condition: { type: "cellValue", operator: "lessThan", value: 5 },
        expected: false,
      },
      {
        name: "less than or equal",
        condition: { type: "cellValue", operator: "lessThanOrEqual", value: 5 },
        expected: true,
      },
      {
        name: "equal to",
        condition: { type: "cellValue", operator: "equalTo", value: 5 },
        expected: true,
      },
      {
        name: "not equal to",
        condition: { type: "cellValue", operator: "notEqualTo", value: 4 },
        expected: true,
      },
      {
        name: "not equal to false",
        condition: { type: "cellValue", operator: "notEqualTo", value: 5 },
        expected: false,
      },
      {
        name: "between",
        condition: { type: "cellValue", operator: "between", value: 4, value2: 6 },
        expected: true,
      },
      {
        name: "between false",
        condition: { type: "cellValue", operator: "between", value: 6, value2: 8 },
        expected: false,
      },
      {
        name: "not between",
        condition: { type: "cellValue", operator: "notBetween", value: 6, value2: 8 },
        expected: true,
      },
      {
        name: "not between false",
        condition: { type: "cellValue", operator: "notBetween", value: 4, value2: 6 },
        expected: false,
      },
    ];

    for (const { condition, expected, name } of cases) {
      const { engine, session } = createHarness();
      const sheetId = activeSheetId(session);

      engine.setCellInput(sheetId, 0, 0, "5");
      session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
      expect(session.conditionalFormats.addCellValueRule(condition, { bgColor: "#fce8e6" })).toBe(true);
      expect(effectiveFormat(engine, session, 0, 0)?.bgColor, name).toBe(
        expected ? "#fce8e6" : undefined,
      );
    }
  });

  it("normalizes between bounds in conditional format rules", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "7");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
    expect(session.conditionalFormats.addCellValueRule(
      { type: "cellValue", operator: "between", value: 10, value2: 5 },
      { bgColor: "#fce8e6" },
    )).toBe(true);

    expect(engine.getState().sheets[sheetId].conditionalFormats?.[0]?.condition).toEqual({
      type: "cellValue",
      operator: "between",
      value: 5,
      value2: 10,
    });
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#fce8e6");
  });

  it("evaluates cell-value formula operands relative to the apply range", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "3");
    engine.setCellInput(sheetId, 1, 0, "7");
    engine.setCellInput(sheetId, 0, 1, "4");
    engine.setCellInput(sheetId, 1, 1, "6");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });

    expect(session.conditionalFormats.addCellValueRule(
      {
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=$B1" },
      },
      { bgColor: "#fce8e6" },
    )).toBe(true);

    expect(engine.getState().sheets[sheetId].conditionalFormats?.[0]?.condition).toEqual({
      type: "cellValue",
      operator: "greaterThan",
      value: { kind: "formula", formula: "=$B1" },
    });
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 1, 0)?.bgColor).toBe("#fce8e6");
  });

  it("evaluates both between operands as relative formulas", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "5");
    engine.setCellInput(sheetId, 1, 0, "9");
    engine.setCellInput(sheetId, 0, 1, "4");
    engine.setCellInput(sheetId, 1, 1, "6");
    engine.setCellInput(sheetId, 0, 2, "10");
    engine.setCellInput(sheetId, 1, 2, "8");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });

    expect(session.conditionalFormats.addCellValueRule(
      {
        type: "cellValue",
        operator: "between",
        value: { kind: "formula", formula: "=B1" },
        value2: { kind: "formula", formula: "=C1" },
      },
      { bgColor: "#fce8e6" },
    )).toBe(true);

    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(engine, session, 1, 0)?.bgColor).toBeUndefined();
  });

  it("evaluates named range and absolute cross-sheet formula operands", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);
    const inputSheetId = engine.addSheet();
    engine.renameSheet(inputSheetId, "Input Data");

    engine.setCellInput(sheetId, 0, 0, "7");
    engine.setCellInput(sheetId, 1, 0, "12");
    engine.setCellInput(sheetId, 0, 1, "10");
    engine.setCellInput(inputSheetId, 0, 0, "8");
    expect(engine.defineNamedRange("Limit", {
      sheetId,
      start: { row: 0, col: 1 },
    })).toBe(true);
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });

    expect(session.conditionalFormats.addCellValueRule(
      {
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=Limit" },
      },
      { bgColor: "#fce8e6" },
    )).toBe(true);
    expect(session.conditionalFormats.addCellValueRule(
      {
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "='Input Data'!$A$1" },
      },
      { textColor: "#0b8043" },
    )).toBe(true);

    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 0, 0)?.textColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 1, 0)).toMatchObject({
      bgColor: "#fce8e6",
      textColor: "#0b8043",
    });
  });

  it("scalarizes range formula operands and ignores operand errors", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "6");
    engine.setCellInput(sheetId, 1, 0, "9");
    engine.setCellInput(sheetId, 0, 1, "5");
    engine.setCellInput(sheetId, 1, 1, "10");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });

    expect(session.conditionalFormats.addCellValueRule(
      {
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=B1:B2" },
      },
      { bgColor: "#fce8e6" },
    )).toBe(true);
    expect(session.conditionalFormats.addCellValueRule(
      {
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=1/0" },
      },
      { textColor: "#0b8043" },
    )).toBe(true);

    expect(effectiveFormat(engine, session, 0, 0)).toMatchObject({
      bgColor: "#fce8e6",
    });
    expect(effectiveFormat(engine, session, 0, 0)?.textColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 1, 0)?.bgColor).toBeUndefined();
  });

  it("rejects malformed conditional format formulas", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "7");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });

    expect(session.conditionalFormats.addRule(
      { type: "formula", formula: "=A1>" },
      { bgColor: "#fce8e6" },
    )).toBe(false);
    expect(session.conditionalFormats.addCellValueRule(
      {
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=B1+" },
      },
      { bgColor: "#fce8e6" },
    )).toBe(false);
    expect(engine.getState().sheets[sheetId].conditionalFormats ?? []).toEqual([]);
  });

  it("exposes conditional-format range and formula input helpers through the session", () => {
    const { engine, session } = createHarness({
      locale: "fr-FR",
      functionLanguage: "fr",
      decimalSeparator: ",",
    });
    const sheetId = activeSheetId(session);

    const ranges = session.conditionalFormats.parseRangeText("A1:B2; C3", ";");
    expect(ranges).toEqual([
      { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
      { start: { row: 2, col: 2 }, end: { row: 2, col: 2 } },
    ]);
    expect(session.conditionalFormats.formatRanges(ranges ?? [], ";")).toBe("A1:B2; C3");
    expect(session.conditionalFormats.parseRangeText("A1; Z99", ";")).toBeNull();

    const rangeRefs = session.conditionalFormats.getRangeHighlightRefs(ranges);
    expect(rangeRefs[0]).toMatchObject({
      label: "A1:B2",
      cells: [
        { row: 0, col: 0 },
        { row: 0, col: 1 },
        { row: 1, col: 0 },
        { row: 1, col: 1 },
      ],
    });
    expect(session.referenceHighlights.dispatch({
      kind: "setReferenceHighlightSource",
      source: {
      kind: "conditionalFormat",
      target: "applyRange",
      ranges,
      },
    })).toBe(true);
    expect(session.referenceHighlights.getActiveHighlights()[0]).toMatchObject({
      label: "A1:B2",
      cells: [
        { row: 0, col: 0 },
        { row: 0, col: 1 },
        { row: 1, col: 0 },
        { row: 1, col: 1 },
      ],
    });

    expect(session.editor.getFormulaArgumentSeparator()).toBe(";");
    expect(session.conditionalFormats.normalizeFormulaInputForUi("SOMME(A1;1,5)")).toBe("=SUM(A1,1.5)");
    expect(session.conditionalFormats.localizeFormulaForUi("=SUM(A1,1.5)")).toBe("=SOMME(A1;1,5)");
    expect(session.conditionalFormats.isFormulaOperandInput("=A1")).toBe(true);
    expect(session.conditionalFormats.isFormulaOperandInput("A1")).toBe(false);
    expect(session.conditionalFormats.isValidFormulaOperandInput("=A1")).toBe(true);

    expect(engine.defineNamedRange("Sales", {
      sheetId,
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    })).toBe(true);
    expect(session.conditionalFormats.formatFormulaReferenceRanges(ranges?.slice(0, 1) ?? [], sheetId, ";"))
      .toBe("Sales");
    const namedRangeRef = session.conditionalFormats.getFormulaHighlightRefs("=Sales")
      .find((ref) => ref.label === "Sales");
    expect(namedRangeRef?.cells).toEqual([
      { row: 0, col: 0 },
      { row: 0, col: 1 },
      { row: 1, col: 0 },
      { row: 1, col: 1 },
    ]);
    expect(session.referenceHighlights.dispatch({
      kind: "setReferenceHighlightSource",
      source: {
      kind: "conditionalFormat",
      target: "formulaInput",
      input: "=Sales",
      },
    })).toBe(true);
    expect(session.referenceHighlights.getActiveHighlights().find((ref) => ref.label === "Sales")?.cells)
      .toEqual([
        { row: 0, col: 0 },
        { row: 0, col: 1 },
        { row: 1, col: 0 },
        { row: 1, col: 1 },
      ]);
    expect(session.referenceHighlights.dispatch({
      kind: "clearReferenceHighlightSource",
      sourceKind: "conditionalFormat",
    })).toBe(true);
    expect(session.referenceHighlights.getActiveHighlights()).toEqual([]);
    expect(session.referenceHighlights.dispatch({
      kind: "setReferenceHighlightSource",
      source: {
        kind: "conditionalFormat",
        target: "formulaInput",
        input: 123,
      },
    })).toBe(false);

    const inserted = session.conditionalFormats.startFormulaReferenceEdit({
      value: "7",
      label: "B2",
      selectionStart: 1,
      selectionEnd: 1,
      target: { row: 1, col: 1 },
      current: { row: 1, col: 1 },
      sheetId,
      replaceNonFormulaValue: true,
    });
    expect(inserted.value).toBe("=B2");

    const replaced = session.conditionalFormats.startFormulaReferenceEdit({
      value: inserted.value,
      label: "B2:C3",
      selectionStart: inserted.cursor,
      selectionEnd: inserted.cursor,
      target: { row: 1, col: 1 },
      current: { row: 2, col: 2 },
      sheetId,
      activeState: inserted.referenceState,
    });
    expect(replaced.value).toBe("=B2:C3");
  });

  it("derives conditional-format panel and selection read models", () => {
    const { engine, session } = createHarness({
      locale: "fr-FR",
      functionLanguage: "fr",
      decimalSeparator: ",",
      thousandsSeparator: " ",
      currencySymbol: "€",
    });
    const sheetId = activeSheetId(session);

    session.toolbar.executeCustomColorCommand({
      kind: "rememberCustomColor",
      color: "#ABCDEF",
    });
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
    expect(session.conditionalFormats.addGreaterThanRule(5, { bgColor: "#fce8e6" })).toBe(true);

    const panelModel = session.conditionalFormats.getPanelViewModel();
    expect(panelModel).toMatchObject({
      customColors: ["#abcdef"],
      formatSettings: {
        currencySymbol: "€",
        dateOrderPreference: "browser",
        decimalSeparator: ",",
        functionLanguage: "fr",
        locale: "fr-FR",
        thousandsSeparator: " ",
      },
      rangeSeparator: ";",
    });
    expect(panelModel.allRules).toBe(engine.getState().sheets[sheetId].conditionalFormats);
    expect(panelModel.allRules).toHaveLength(1);

    let selectionModel = session.conditionalFormats.getSelectionViewModel(";");
    expect(selectionModel).toEqual({
      activeSheetId: sheetId,
      rulesMenuAvailability: {
        clearAll: true,
        clearSelected: true,
      },
      selectionRangeText: "A1:B2",
      selectionRanges: session.getState().selection.ranges,
    });

    session.selection.setRange({ row: 4, col: 4 }, { row: 4, col: 4 });
    selectionModel = session.conditionalFormats.getSelectionViewModel(";");
    expect(selectionModel.rulesMenuAvailability).toEqual({
      clearAll: true,
      clearSelected: false,
    });
    expect(selectionModel.selectionRangeText).toBe("E5");
  });

  it("evaluates text formula operands", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "Project Alpha");
    engine.setCellInput(sheetId, 0, 1, "alpha");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });

    expect(session.conditionalFormats.addRule(
      {
        type: "text",
        operator: "contains",
        value: { kind: "formula", formula: "=B1" },
      },
      { bgColor: "#fce8e6" },
    )).toBe(true);

    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#fce8e6");
  });

  it("evaluates text and blank conditional format rules", () => {
    const cases: Array<{
      input?: string;
      condition: ConditionalFormatCondition;
      expected: boolean;
      name: string;
    }> = [
      {
        name: "text contains",
        input: "Project Alpha",
        condition: { type: "text", operator: "contains", value: "alpha" },
        expected: true,
      },
      {
        name: "text does not contain",
        input: "Project Alpha",
        condition: { type: "text", operator: "notContains", value: "beta" },
        expected: true,
      },
      {
        name: "text begins with",
        input: "Project Alpha",
        condition: { type: "text", operator: "beginsWith", value: "project" },
        expected: true,
      },
      {
        name: "text ends with",
        input: "Project Alpha",
        condition: { type: "text", operator: "endsWith", value: "ALPHA" },
        expected: true,
      },
      {
        name: "text is exactly",
        input: "Project Alpha",
        condition: { type: "text", operator: "equalTo", value: "project alpha" },
        expected: true,
      },
      {
        name: "text contains false",
        input: "Project Alpha",
        condition: { type: "text", operator: "contains", value: "done" },
        expected: false,
      },
      {
        name: "blank",
        condition: { type: "blank", operator: "blank" },
        expected: true,
      },
      {
        name: "non blank",
        input: "Project Alpha",
        condition: { type: "blank", operator: "nonBlank" },
        expected: true,
      },
      {
        name: "non blank false",
        condition: { type: "blank", operator: "nonBlank" },
        expected: false,
      },
      {
        name: "error",
        input: "=1/0",
        condition: { type: "error", operator: "error" },
        expected: true,
      },
      {
        name: "no error",
        input: "Project Alpha",
        condition: { type: "error", operator: "nonError" },
        expected: true,
      },
      {
        name: "no error false",
        input: "=1/0",
        condition: { type: "error", operator: "nonError" },
        expected: false,
      },
    ];

    for (const { condition, expected, input, name } of cases) {
      const { engine, session } = createHarness();
      const sheetId = activeSheetId(session);

      if (input !== undefined) {
        engine.setCellInput(sheetId, 0, 0, input);
      }
      session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
      expect(session.conditionalFormats.addRule(condition, { bgColor: "#fce8e6" })).toBe(true);
      expect(effectiveFormat(engine, session, 0, 0)?.bgColor, name).toBe(
        expected ? "#fce8e6" : undefined,
      );
    }
  });

  it("evaluates duplicate and unique value conditional format rules across apply ranges", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "Alpha");
    engine.setCellInput(sheetId, 1, 0, "alpha");
    engine.setCellInput(sheetId, 2, 0, "Beta");
    engine.setCellInput(sheetId, 3, 0, "5");
    engine.setCellInput(sheetId, 4, 0, "5");
    session.selection.setRange({ row: 0, col: 0 }, { row: 5, col: 0 });

    expect(session.conditionalFormats.addRule(
      { type: "duplicateValues", operator: "duplicate" },
      { bgColor: "#fce8e6" },
    )).toBe(true);

    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(engine, session, 1, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(engine, session, 2, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 3, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(engine, session, 4, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(engine, session, 5, 0)?.bgColor).toBeUndefined();

    expect(session.conditionalFormats.addRule(
      { type: "duplicateValues", operator: "unique" },
      { textColor: "#0b8043" },
    )).toBe(true);

    expect(effectiveFormat(engine, session, 0, 0)?.textColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 2, 0)?.textColor).toBe("#0b8043");
    expect(effectiveFormat(engine, session, 5, 0)?.textColor).toBeUndefined();
  });

  it("evaluates two-color scale conditional format rules over numeric apply ranges", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "0");
    engine.setCellInput(sheetId, 1, 0, "50");
    engine.setCellInput(sheetId, 2, 0, "100");
    engine.setCellInput(sheetId, 3, 0, "Text");
    session.selection.setRange({ row: 0, col: 0 }, { row: 4, col: 0 });

    expect(session.conditionalFormats.addRule(
      { type: "colorScale", minColor: "#000", maxColor: "#fff" },
      {},
    )).toBe(true);

    const rule = engine.getState().sheets[sheetId].conditionalFormats?.[0];
    expect(rule?.condition).toEqual({
      type: "colorScale",
      minColor: "#000000",
      maxColor: "#ffffff",
    });
    expect(rule?.format).toEqual({ bgColor: "#000000" });
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#000000");
    expect(effectiveFormat(engine, session, 1, 0)?.bgColor).toBe("#808080");
    expect(effectiveFormat(engine, session, 2, 0)?.bgColor).toBe("#ffffff");
    expect(effectiveFormat(engine, session, 3, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 4, 0)?.bgColor).toBeUndefined();
  });

  it("uses the max color when every color-scale value is equal", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "5");
    engine.setCellInput(sheetId, 1, 0, "5");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });

    expect(session.conditionalFormats.addRule(
      { type: "colorScale", minColor: "#112233", maxColor: "#445566" },
      {},
    )).toBe(true);

    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#445566");
    expect(effectiveFormat(engine, session, 1, 0)?.bgColor).toBe("#445566");
  });

  it("evaluates two-color scale rules with numeric stop values", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "0");
    engine.setCellInput(sheetId, 1, 0, "25");
    engine.setCellInput(sheetId, 2, 0, "50");
    engine.setCellInput(sheetId, 3, 0, "75");
    engine.setCellInput(sheetId, 4, 0, "100");
    session.selection.setRange({ row: 0, col: 0 }, { row: 4, col: 0 });

    expect(session.conditionalFormats.addRule(
      {
        type: "colorScale",
        minColor: "#000",
        min: { type: "number", value: 25 },
        maxColor: "#fff",
        max: { type: "number", value: 75 },
      },
      {},
    )).toBe(true);

    const rule = engine.getState().sheets[sheetId].conditionalFormats?.[0];
    expect(rule?.condition).toEqual({
      type: "colorScale",
      minColor: "#000000",
      min: { type: "number", value: 25 },
      maxColor: "#ffffff",
      max: { type: "number", value: 75 },
    });
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#000000");
    expect(effectiveFormat(engine, session, 1, 0)?.bgColor).toBe("#000000");
    expect(effectiveFormat(engine, session, 2, 0)?.bgColor).toBe("#808080");
    expect(effectiveFormat(engine, session, 3, 0)?.bgColor).toBe("#ffffff");
    expect(effectiveFormat(engine, session, 4, 0)?.bgColor).toBe("#ffffff");
  });

  it("evaluates two-color scale rules with percent and percentile stop values", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "0");
    engine.setCellInput(sheetId, 1, 0, "25");
    engine.setCellInput(sheetId, 2, 0, "50");
    engine.setCellInput(sheetId, 3, 0, "75");
    engine.setCellInput(sheetId, 4, 0, "100");
    session.selection.setRange({ row: 0, col: 0 }, { row: 4, col: 0 });

    expect(session.conditionalFormats.addRule(
      {
        type: "colorScale",
        minColor: "#000",
        min: { type: "percent", value: 25 },
        maxColor: "#fff",
        max: { type: "percentile", value: 75 },
      },
      {},
    )).toBe(true);

    const rule = engine.getState().sheets[sheetId].conditionalFormats?.[0];
    expect(rule?.condition).toEqual({
      type: "colorScale",
      minColor: "#000000",
      min: { type: "percent", value: 25 },
      maxColor: "#ffffff",
      max: { type: "percentile", value: 75 },
    });
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#000000");
    expect(effectiveFormat(engine, session, 1, 0)?.bgColor).toBe("#000000");
    expect(effectiveFormat(engine, session, 2, 0)?.bgColor).toBe("#808080");
    expect(effectiveFormat(engine, session, 3, 0)?.bgColor).toBe("#ffffff");
    expect(effectiveFormat(engine, session, 4, 0)?.bgColor).toBe("#ffffff");
  });

  it("evaluates two-color scale rules with formula stop values", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "0");
    engine.setCellInput(sheetId, 1, 0, "50");
    engine.setCellInput(sheetId, 2, 0, "100");
    engine.setCellInput(sheetId, 0, 1, "25");
    engine.setCellInput(sheetId, 0, 2, "75");
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 0 });

    expect(session.conditionalFormats.addRule(
      {
        type: "colorScale",
        minColor: "#000",
        min: { type: "formula", value: { kind: "formula", formula: "=B1" } },
        maxColor: "#fff",
        max: { type: "formula", value: { kind: "formula", formula: "=C1" } },
      },
      {},
    )).toBe(true);

    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#000000");
    expect(effectiveFormat(engine, session, 1, 0)?.bgColor).toBe("#808080");
    expect(effectiveFormat(engine, session, 2, 0)?.bgColor).toBe("#ffffff");
  });

  it("rejects invalid color-scale formula stops", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "0");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });

    expect(session.conditionalFormats.addRule(
      {
        type: "colorScale",
        minColor: "#000",
        min: { type: "formula", value: { kind: "formula", formula: "=B1+" } },
        maxColor: "#fff",
      },
      {},
    )).toBe(false);
    expect(engine.getState().sheets[sheetId].conditionalFormats ?? []).toEqual([]);

    expect(session.conditionalFormats.addRule(
      {
        type: "colorScale",
        minColor: "#000",
        min: { type: "percent", value: -1 },
        maxColor: "#fff",
      },
      {},
    )).toBe(false);
    expect(session.conditionalFormats.addRule(
      {
        type: "colorScale",
        minColor: "#000",
        mid: { type: "percentile", value: 50 },
        maxColor: "#fff",
      },
      {},
    )).toBe(false);
    expect(engine.getState().sheets[sheetId].conditionalFormats ?? []).toEqual([]);
  });

  it("evaluates three-color scale conditional format rules", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "0");
    engine.setCellInput(sheetId, 1, 0, "25");
    engine.setCellInput(sheetId, 2, 0, "50");
    engine.setCellInput(sheetId, 3, 0, "75");
    engine.setCellInput(sheetId, 4, 0, "100");
    session.selection.setRange({ row: 0, col: 0 }, { row: 4, col: 0 });

    expect(session.conditionalFormats.addRule(
      {
        type: "colorScale",
        minColor: "#000",
        midColor: "#f00",
        maxColor: "#fff",
      },
      {},
    )).toBe(true);

    const rule = engine.getState().sheets[sheetId].conditionalFormats?.[0];
    expect(rule?.condition).toEqual({
      type: "colorScale",
      minColor: "#000000",
      midColor: "#ff0000",
      maxColor: "#ffffff",
    });
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#000000");
    expect(effectiveFormat(engine, session, 1, 0)?.bgColor).toBe("#800000");
    expect(effectiveFormat(engine, session, 2, 0)?.bgColor).toBe("#ff0000");
    expect(effectiveFormat(engine, session, 3, 0)?.bgColor).toBe("#ff8080");
    expect(effectiveFormat(engine, session, 4, 0)?.bgColor).toBe("#ffffff");
  });

  it("evaluates three-color scale rules with explicit midpoint stops", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "0");
    engine.setCellInput(sheetId, 1, 0, "25");
    engine.setCellInput(sheetId, 2, 0, "50");
    engine.setCellInput(sheetId, 3, 0, "75");
    engine.setCellInput(sheetId, 4, 0, "100");
    engine.setCellInput(sheetId, 0, 1, "25");
    session.selection.setRange({ row: 0, col: 0 }, { row: 4, col: 0 });

    expect(session.conditionalFormats.addRule(
      {
        type: "colorScale",
        minColor: "#000",
        midColor: "#f00",
        mid: { type: "formula", value: { kind: "formula", formula: "=B1" } },
        maxColor: "#fff",
      },
      {},
    )).toBe(true);

    const rule = engine.getState().sheets[sheetId].conditionalFormats?.[0];
    expect(rule?.condition).toEqual({
      type: "colorScale",
      minColor: "#000000",
      midColor: "#ff0000",
      mid: { type: "formula", value: { kind: "formula", formula: "=B1" } },
      maxColor: "#ffffff",
    });
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#000000");
    expect(effectiveFormat(engine, session, 1, 0)?.bgColor).toBe("#ff0000");
    expect(effectiveFormat(engine, session, 2, 0)?.bgColor).toBe("#ff5555");
    expect(effectiveFormat(engine, session, 4, 0)?.bgColor).toBe("#ffffff");
  });

  it("evaluates data bar conditional format rules with automatic stops", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "0");
    engine.setCellInput(sheetId, 1, 0, "25");
    engine.setCellInput(sheetId, 2, 0, "50");
    engine.setCellInput(sheetId, 3, 0, "100");
    engine.setCellInput(sheetId, 4, 0, "-20");
    engine.setCellInput(sheetId, 5, 0, "Text");
    session.selection.setRange({ row: 0, col: 0 }, { row: 5, col: 0 });

    expect(session.conditionalFormats.addRule(
      { type: "dataBar", color: "#4f86f7" },
      {},
    )).toBe(true);

    const rule = engine.getState().sheets[sheetId].conditionalFormats?.[0];
    expect(rule?.condition).toEqual({
      type: "dataBar",
      color: "#4f86f7",
    });
    expect(rule?.format).toEqual({});
    expect(effectiveFormat(engine, session, 0, 0)?.dataBar).toEqual({
      color: "#4f86f7",
      ratio: 0,
      axisRatio: 1 / 6,
      axisColor: "#6b7280",
      direction: "positive",
      showValue: true,
    });
    expect(effectiveFormat(engine, session, 1, 0)?.dataBar).toEqual({
      color: "#4f86f7",
      ratio: 0.25,
      axisRatio: 1 / 6,
      axisColor: "#6b7280",
      direction: "positive",
      showValue: true,
    });
    expect(effectiveFormat(engine, session, 2, 0)?.dataBar).toEqual({
      color: "#4f86f7",
      ratio: 0.5,
      axisRatio: 1 / 6,
      axisColor: "#6b7280",
      direction: "positive",
      showValue: true,
    });
    expect(effectiveFormat(engine, session, 3, 0)?.dataBar).toEqual({
      color: "#4f86f7",
      ratio: 1,
      axisRatio: 1 / 6,
      axisColor: "#6b7280",
      direction: "positive",
      showValue: true,
    });
    expect(effectiveFormat(engine, session, 4, 0)?.dataBar).toEqual({
      color: "#ea4335",
      ratio: 1,
      axisRatio: 1 / 6,
      axisColor: "#6b7280",
      direction: "negative",
      showValue: true,
    });
    expect(effectiveFormat(engine, session, 5, 0)?.dataBar).toBeUndefined();
  });

  it("evaluates data bar rules with explicit stops and hidden values", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "0");
    engine.setCellInput(sheetId, 1, 0, "25");
    engine.setCellInput(sheetId, 2, 0, "50");
    engine.setCellInput(sheetId, 3, 0, "100");
    engine.setCellInput(sheetId, 0, 1, "25");
    engine.setCellInput(sheetId, 0, 2, "75");
    session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 0 });

    expect(session.conditionalFormats.addRule(
      {
        type: "dataBar",
        color: "#34a853",
        min: { type: "formula", value: { kind: "formula", formula: "=B1" } },
        max: { type: "formula", value: { kind: "formula", formula: "=C1" } },
        showValue: false,
      },
      {},
    )).toBe(true);

    expect(effectiveFormat(engine, session, 1, 0)?.dataBar).toEqual({
      color: "#34a853",
      ratio: 0,
      axisRatio: 0,
      axisColor: "#6b7280",
      direction: "positive",
      showValue: false,
    });
    expect(effectiveFormat(engine, session, 2, 0)?.dataBar).toEqual({
      color: "#34a853",
      ratio: 0.5,
      axisRatio: 0,
      axisColor: "#6b7280",
      direction: "positive",
      showValue: false,
    });
    expect(effectiveFormat(engine, session, 3, 0)?.dataBar).toEqual({
      color: "#34a853",
      ratio: 1,
      axisRatio: 0,
      axisColor: "#6b7280",
      direction: "positive",
      showValue: false,
    });
  });

  it("evaluates data bar rules with automatic zero axis and negative colors", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "-100");
    engine.setCellInput(sheetId, 1, 0, "-50");
    engine.setCellInput(sheetId, 2, 0, "0");
    engine.setCellInput(sheetId, 3, 0, "50");
    engine.setCellInput(sheetId, 4, 0, "100");
    session.selection.setRange({ row: 0, col: 0 }, { row: 4, col: 0 });

    expect(session.conditionalFormats.addRule(
      {
        type: "dataBar",
        color: "#4f86f7",
        negativeColor: "#fbbc04",
        axisColor: "#111827",
      },
      {},
    )).toBe(true);

    const rule = engine.getState().sheets[sheetId].conditionalFormats?.[0];
    expect(rule?.condition).toEqual({
      type: "dataBar",
      color: "#4f86f7",
      negativeColor: "#fbbc04",
      axisColor: "#111827",
    });
    expect(effectiveFormat(engine, session, 0, 0)?.dataBar).toEqual({
      color: "#fbbc04",
      ratio: 1,
      axisRatio: 0.5,
      axisColor: "#111827",
      direction: "negative",
      showValue: true,
    });
    expect(effectiveFormat(engine, session, 1, 0)?.dataBar).toEqual({
      color: "#fbbc04",
      ratio: 0.5,
      axisRatio: 0.5,
      axisColor: "#111827",
      direction: "negative",
      showValue: true,
    });
    expect(effectiveFormat(engine, session, 2, 0)?.dataBar).toEqual({
      color: "#4f86f7",
      ratio: 0,
      axisRatio: 0.5,
      axisColor: "#111827",
      direction: "positive",
      showValue: true,
    });
    expect(effectiveFormat(engine, session, 3, 0)?.dataBar).toEqual({
      color: "#4f86f7",
      ratio: 0.5,
      axisRatio: 0.5,
      axisColor: "#111827",
      direction: "positive",
      showValue: true,
    });
  });

  it("rejects invalid data bar stop values", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "1");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });

    expect(session.conditionalFormats.addRule(
      {
        type: "dataBar",
        color: "#4f86f7",
        min: { type: "percent", value: -1 },
      },
      {},
    )).toBe(false);
    expect(session.conditionalFormats.addRule(
      {
        type: "dataBar",
        color: "#4f86f7",
        max: { type: "percentile", value: 101 },
      },
      {},
    )).toBe(false);
    expect(session.conditionalFormats.addRule(
      { type: "dataBar", color: "not-a-color" },
      {},
    )).toBe(false);
    expect(session.conditionalFormats.addRule(
      { type: "dataBar", color: "#4f86f7", negativeColor: "not-a-color" },
      {},
    )).toBe(false);
    expect(engine.getState().sheets[sheetId].conditionalFormats ?? []).toEqual([]);
  });

  it("evaluates top ranked value conditional format rules with ties", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "100");
    engine.setCellInput(sheetId, 1, 0, "90");
    engine.setCellInput(sheetId, 2, 0, "90");
    engine.setCellInput(sheetId, 3, 0, "80");
    engine.setCellInput(sheetId, 4, 0, "Text");
    session.selection.setRange({ row: 0, col: 0 }, { row: 4, col: 0 });

    expect(session.conditionalFormats.addRule(
      { type: "rankedValues", direction: "top", mode: "count", value: 2 },
      { bgColor: "#fce8e6" },
    )).toBe(true);

    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(engine, session, 1, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(engine, session, 2, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(engine, session, 3, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 4, 0)?.bgColor).toBeUndefined();
  });

  it("evaluates bottom ranked value percentage rules with ties", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.setCellInput(sheetId, 2, 0, "2");
    engine.setCellInput(sheetId, 3, 0, "3");
    engine.setCellInput(sheetId, 4, 0, "4");
    session.selection.setRange({ row: 0, col: 0 }, { row: 4, col: 0 });

    expect(session.conditionalFormats.addRule(
      { type: "rankedValues", direction: "bottom", mode: "percent", value: 40 },
      { textColor: "#0b8043" },
    )).toBe(true);

    expect(effectiveFormat(engine, session, 0, 0)?.textColor).toBe("#0b8043");
    expect(effectiveFormat(engine, session, 1, 0)?.textColor).toBe("#0b8043");
    expect(effectiveFormat(engine, session, 2, 0)?.textColor).toBe("#0b8043");
    expect(effectiveFormat(engine, session, 3, 0)?.textColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 4, 0)?.textColor).toBeUndefined();
  });

  it("rejects invalid ranked value conditional format rules", () => {
    const { session } = createHarness();

    expect(session.conditionalFormats.addRule(
      { type: "rankedValues", direction: "top", mode: "count", value: 0 },
      { bgColor: "#fce8e6" },
    )).toBe(false);
    expect(session.conditionalFormats.addRule(
      { type: "rankedValues", direction: "bottom", mode: "percent", value: 101 },
      { bgColor: "#fce8e6" },
    )).toBe(false);
  });

  it("evaluates average value conditional format rules", () => {
    const cases: Array<{
      operator: "aboveAverage" | "belowAverage" | "atOrAboveAverage" | "atOrBelowAverage";
      expectedRows: number[];
      name: string;
    }> = [
      { name: "above average", operator: "aboveAverage", expectedRows: [2, 3] },
      { name: "below average", operator: "belowAverage", expectedRows: [0, 1] },
      { name: "at or above average", operator: "atOrAboveAverage", expectedRows: [1, 2] },
      { name: "at or below average", operator: "atOrBelowAverage", expectedRows: [0, 1] },
    ];

    for (const { operator, expectedRows, name } of cases) {
      const { engine, session } = createHarness();
      const sheetId = activeSheetId(session);

      if (operator === "aboveAverage" || operator === "belowAverage") {
        engine.setCellInput(sheetId, 0, 0, "1");
        engine.setCellInput(sheetId, 1, 0, "2");
        engine.setCellInput(sheetId, 2, 0, "3");
        engine.setCellInput(sheetId, 3, 0, "4");
        engine.setCellInput(sheetId, 4, 0, "Text");
        session.selection.setRange({ row: 0, col: 0 }, { row: 4, col: 0 });
      } else {
        engine.setCellInput(sheetId, 0, 0, "1");
        engine.setCellInput(sheetId, 1, 0, "2");
        engine.setCellInput(sheetId, 2, 0, "3");
        engine.setCellInput(sheetId, 3, 0, "Text");
        session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 0 });
      }

      expect(session.conditionalFormats.addRule(
        { type: "averageValues", operator },
        { bgColor: "#fce8e6" },
      )).toBe(true);

      for (let row = 0; row <= 4; row += 1) {
        expect(effectiveFormat(engine, session, row, 0)?.bgColor, `${name} row ${row}`).toBe(
          expectedRows.includes(row) ? "#fce8e6" : undefined,
        );
      }
    }
  });

  it("does not apply average value rules when there are no numeric cells", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "Text");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });

    expect(session.conditionalFormats.addRule(
      { type: "averageValues", operator: "aboveAverage" },
      { bgColor: "#fce8e6" },
    )).toBe(true);
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 1, 0)?.bgColor).toBeUndefined();
  });

  it("evaluates custom formula conditional format rules relative to the apply range", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "4");
    engine.setCellInput(sheetId, 1, 0, "8");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });

    expect(session.conditionalFormats.addRule(
      { type: "formula", formula: "=A1>5" },
      { bgColor: "#fce8e6" },
    )).toBe(true);

    expect(engine.getState().sheets[sheetId].conditionalFormats?.[0]?.condition).toEqual({
      type: "formula",
      formula: "=A1>5",
    });
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 1, 0)?.bgColor).toBe("#fce8e6");
  });

  it("honors mixed absolute references in custom formula conditional formats", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "Done");
    engine.setCellInput(sheetId, 1, 0, "Todo");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 2 });

    expect(session.conditionalFormats.addRule(
      { type: "formula", formula: '=$A1="Done"' },
      { bgColor: "#fce8e6" },
    )).toBe(true);

    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(engine, session, 0, 1)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(engine, session, 1, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 1, 1)?.bgColor).toBeUndefined();
  });

  it("treats custom formula errors as non-matches", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "8");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });

    expect(session.conditionalFormats.addRule(
      { type: "formula", formula: "=1/0" },
      { bgColor: "#fce8e6" },
    )).toBe(true);

    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBeUndefined();
  });

  it("evaluates explicit date conditional format rules by date portion", () => {
    const cases: Array<{
      condition: ConditionalFormatCondition;
      expected: boolean;
      name: string;
    }> = [
      {
        name: "date is",
        condition: { type: "date", operator: "dateIs", value: buildDateSerial(2026, 4, 28) },
        expected: true,
      },
      {
        name: "date before",
        condition: { type: "date", operator: "dateBefore", value: buildDateSerial(2026, 4, 29) },
        expected: true,
      },
      {
        name: "date on or before",
        condition: { type: "date", operator: "dateOnOrBefore", value: buildDateSerial(2026, 4, 28) },
        expected: true,
      },
      {
        name: "date after",
        condition: { type: "date", operator: "dateAfter", value: buildDateSerial(2026, 4, 27) },
        expected: true,
      },
      {
        name: "date on or after",
        condition: { type: "date", operator: "dateOnOrAfter", value: buildDateSerial(2026, 4, 28) },
        expected: true,
      },
      {
        name: "date after false",
        condition: { type: "date", operator: "dateAfter", value: buildDateSerial(2026, 4, 28) },
        expected: false,
      },
    ];

    for (const { condition, expected, name } of cases) {
      const { engine, session } = createHarness();
      const sheetId = activeSheetId(session);

      engine.setCellInput(sheetId, 0, 0, "2026-04-28 13:30");
      session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
      expect(session.conditionalFormats.addRule(condition, { bgColor: "#fce8e6" })).toBe(true);
      expect(effectiveFormat(engine, session, 0, 0)?.bgColor, name).toBe(
        expected ? "#fce8e6" : undefined,
      );
    }
  });

  it("evaluates date formula operands", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "2026-04-28");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });

    expect(session.conditionalFormats.addRule(
      {
        type: "date",
        operator: "dateAfter",
        value: { kind: "formula", formula: "=DATE(2026,4,27)" },
      },
      { bgColor: "#fce8e6" },
    )).toBe(true);

    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#fce8e6");
  });

  it("evaluates relative date conditional format rules against the supplied clock", () => {
    const now = new Date(2026, 3, 28, 12, 0, 0);
    const inputs = [
      "2026-03-31",
      "2026-04-21",
      "2026-04-22",
      "2026-04-26",
      "2026-04-27",
      "2026-04-28",
      "2026-04-29",
      "2026-05-01",
      "2026-05-03",
    ];
    const cases: Array<{
      operator: ConditionalFormatRelativeDateOperator;
      matchingRows: number[];
      name: string;
    }> = [
      { name: "yesterday", operator: "yesterday", matchingRows: [4] },
      { name: "today", operator: "today", matchingRows: [5] },
      { name: "tomorrow", operator: "tomorrow", matchingRows: [6] },
      { name: "last 7 days", operator: "last7Days", matchingRows: [2, 3, 4, 5] },
      { name: "last week", operator: "lastWeek", matchingRows: [1, 2] },
      { name: "this week", operator: "thisWeek", matchingRows: [3, 4, 5, 6, 7] },
      { name: "next week", operator: "nextWeek", matchingRows: [8] },
      { name: "last month", operator: "lastMonth", matchingRows: [0] },
      { name: "this month", operator: "thisMonth", matchingRows: [1, 2, 3, 4, 5, 6] },
      { name: "next month", operator: "nextMonth", matchingRows: [7, 8] },
    ];

    for (const { operator, matchingRows, name } of cases) {
      const { engine, session } = createHarness({ locale: "en-US" });
      const sheetId = activeSheetId(session);

      for (const [row, input] of inputs.entries()) {
        engine.setCellInput(sheetId, row, 0, input);
      }
      session.selection.setRange({ row: 0, col: 0 }, { row: inputs.length - 1, col: 0 });

      expect(session.conditionalFormats.addRule(
        { type: "date", operator },
        { bgColor: "#fce8e6" },
      )).toBe(true);

      for (const [row] of inputs.entries()) {
        expect(effectiveFormat(engine, session, row, 0, { now, locale: "en-US" })?.bgColor, `${name} row ${row}`)
          .toBe(matchingRows.includes(row) ? "#fce8e6" : undefined);
      }
    }
  });

  it("evaluates week-based relative date rules using the locale first day of week", () => {
    const { engine, session } = createHarness({ locale: "fr-FR" });
    const sheetId = activeSheetId(session);
    const now = new Date(2026, 3, 28, 12, 0, 0);

    engine.setCellInput(sheetId, 0, 0, "2026-04-26");
    engine.setCellInput(sheetId, 1, 0, "2026-04-27");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });

    expect(session.conditionalFormats.addRule(
      { type: "date", operator: "thisWeek" },
      { bgColor: "#fce8e6" },
    )).toBe(true);

    expect(effectiveFormat(engine, session, 0, 0, { now, locale: "fr-FR" })?.bgColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 1, 0, { now, locale: "fr-FR" })?.bgColor).toBe("#fce8e6");
  });

  it("updates, deletes, and reorders rules with history", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "9");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
    session.conditionalFormats.addGreaterThanRule(5, { bgColor: "#fce8e6" });
    const firstRuleId = engine.getState().sheets[sheetId].conditionalFormats?.[0]?.id;
    session.conditionalFormats.addGreaterThanRule(3, { bgColor: "#d7f4df" });
    const secondRuleId = engine.getState().sheets[sheetId].conditionalFormats?.[0]?.id;

    if (!firstRuleId || !secondRuleId) throw new Error("Expected rule ids");
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#d7f4df");

    expect(session.conditionalFormats.moveRule(secondRuleId, "down")).toBe(true);
    expect(engine.getState().sheets[sheetId].conditionalFormats?.map((rule) => rule.id)).toEqual([
      firstRuleId,
      secondRuleId,
    ]);
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#fce8e6");

    expect(session.conditionalFormats.updateGreaterThanRule(firstRuleId, 10, {
      bgColor: "#fff4cc",
    })).toBe(true);
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#d7f4df");

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#fce8e6");
    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#d7f4df");

    expect(session.conditionalFormats.deleteRule(secondRuleId)).toBe(true);
    expect(engine.getState().sheets[sheetId].conditionalFormats?.map((rule) => rule.id)).toEqual([
      firstRuleId,
    ]);
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBeUndefined();

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getState().sheets[sheetId].conditionalFormats?.map((rule) => rule.id)).toEqual([
      firstRuleId,
      secondRuleId,
    ]);
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#d7f4df");
  });

  it("duplicates rules below the source rule with history", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "9");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
    expect(session.conditionalFormats.addGreaterThanRule(5, {
      bgColor: "#fce8e6",
      italic: true,
    }, undefined, true)).toBe(true);

    const sourceRule = engine.getState().sheets[sheetId].conditionalFormats?.[0];
    if (!sourceRule) throw new Error("Expected source rule");

    expect(session.conditionalFormats.duplicateRule(sourceRule.id)).toBe(true);
    const rules = engine.getState().sheets[sheetId].conditionalFormats ?? [];
    expect(rules).toHaveLength(2);
    expect(rules[0].id).toBe(sourceRule.id);
    expect(rules[1].id).not.toBe(sourceRule.id);
    expect(rules[1].condition).toEqual(sourceRule.condition);
    expect(rules[1].format).toEqual(sourceRule.format);
    expect(rules[1].ranges).toEqual(sourceRule.ranges);
    expect(rules[1].stopIfTrue).toBe(true);

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getState().sheets[sheetId].conditionalFormats).toHaveLength(1);
    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(engine.getState().sheets[sheetId].conditionalFormats).toHaveLength(2);
  });

  it("adds and updates rules with explicit apply ranges", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "9");
    engine.setCellInput(sheetId, 0, 1, "9");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });

    expect(session.conditionalFormats.addGreaterThanRule(
      5,
      { bgColor: "#fce8e6" },
      [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
    )).toBe(true);
    const ruleId = engine.getState().sheets[sheetId].conditionalFormats?.[0]?.id;
    if (!ruleId) throw new Error("Expected rule id");

    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 0, 1)?.bgColor).toBe("#fce8e6");

    expect(session.conditionalFormats.updateGreaterThanRule(
      ruleId,
      5,
      { bgColor: "#d7f4df" },
      [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
    )).toBe(true);
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#d7f4df");
    expect(effectiveFormat(engine, session, 0, 1)?.bgColor).toBeUndefined();
    expect(engine.getState().sheets[sheetId].conditionalFormats?.[0]?.ranges).toEqual([
      { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
    ]);

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 0, 1)?.bgColor).toBe("#fce8e6");
  });

  it("rejects conditional format ranges outside the grid", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    expect(session.conditionalFormats.addGreaterThanRule(
      5,
      { bgColor: "#fce8e6" },
      [{ start: { row: -1, col: 0 }, end: { row: 0, col: 0 } }],
    )).toBe(false);
    expect(engine.getState().sheets[sheetId].conditionalFormats ?? []).toEqual([]);
  });

  it("clears selected conditional format rules with history", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "9");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
    expect(session.conditionalFormats.addGreaterThanRule(5, { bgColor: "#fce8e6" })).toBe(true);
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#fce8e6");

    expect(session.conditionalFormats.clearSelectedRules()).toBe(true);
    expect(engine.getState().sheets[sheetId].conditionalFormats ?? []).toEqual([]);
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBeUndefined();

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getState().sheets[sheetId].conditionalFormats).toHaveLength(1);
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#fce8e6");
  });

  it("trims conditional format ranges around a partially cleared selection", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    for (let row = 0; row < 3; row += 1) {
      for (let col = 0; col < 3; col += 1) {
        engine.setCellInput(sheetId, row, col, "9");
      }
    }

    expect(session.conditionalFormats.addGreaterThanRule(
      5,
      { bgColor: "#fce8e6" },
      [{ start: { row: 0, col: 0 }, end: { row: 2, col: 2 } }],
    )).toBe(true);

    session.selection.setRange({ row: 1, col: 1 }, { row: 1, col: 1 });
    expect(session.conditionalFormats.clearSelectedRules()).toBe(true);

    expect(engine.getState().sheets[sheetId].conditionalFormats?.[0]?.ranges).toEqual([
      { start: { row: 0, col: 0 }, end: { row: 0, col: 2 } },
      { start: { row: 2, col: 0 }, end: { row: 2, col: 2 } },
      { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } },
      { start: { row: 1, col: 2 }, end: { row: 1, col: 2 } },
    ]);
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(engine, session, 1, 1)?.bgColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 2, 2)?.bgColor).toBe("#fce8e6");
  });

  it("clears only overlapping ranges from a multi-range conditional format rule", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "9");
    engine.setCellInput(sheetId, 1, 0, "9");
    engine.setCellInput(sheetId, 0, 2, "9");
    engine.setCellInput(sheetId, 1, 2, "9");

    expect(session.conditionalFormats.addGreaterThanRule(
      5,
      { bgColor: "#fce8e6" },
      [
        { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
        { start: { row: 0, col: 2 }, end: { row: 1, col: 2 } },
      ],
    )).toBe(true);

    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    expect(session.conditionalFormats.clearSelectedRules()).toBe(true);

    expect(engine.getState().sheets[sheetId].conditionalFormats?.[0]?.ranges).toEqual([
      { start: { row: 0, col: 2 }, end: { row: 1, col: 2 } },
    ]);
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 0, 2)?.bgColor).toBe("#fce8e6");
  });

  it("clears all conditional format rules on the active sheet", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "9");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
    expect(session.conditionalFormats.addGreaterThanRule(5, { bgColor: "#fce8e6" })).toBe(true);
    expect(session.conditionalFormats.addGreaterThanRule(3, { textColor: "#0b8043" })).toBe(true);

    expect(session.conditionalFormats.clearAllRules()).toBe(true);
    expect(engine.getState().sheets[sheetId].conditionalFormats ?? []).toEqual([]);
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 0, 0)?.textColor).toBeUndefined();

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getState().sheets[sheetId].conditionalFormats).toHaveLength(2);
  });

  it("rewrites custom conditional formulas during structural row inserts", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 1, 1, "Done");
    engine.setCellInput(sheetId, 2, 1, "Todo");
    session.selection.setRange({ row: 1, col: 0 }, { row: 2, col: 0 });

    expect(session.conditionalFormats.addRule(
      { type: "formula", formula: '=$B2="Done"' },
      { bgColor: "#fce8e6" },
    )).toBe(true);

    expect(effectiveFormat(engine, session, 1, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(engine, session, 2, 0)?.bgColor).toBeUndefined();

    expect(engine.insertRows(sheetId, 0)).toBe(true);

    const rule = engine.getState().sheets[sheetId].conditionalFormats?.[0];
    expect(rule?.ranges).toEqual([
      { start: { row: 2, col: 0 }, end: { row: 3, col: 0 } },
    ]);
    expect(rule?.condition).toEqual({
      type: "formula",
      formula: '=$B3="Done"',
    });
    expect(effectiveFormat(engine, session, 2, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(engine, session, 3, 0)?.bgColor).toBeUndefined();
  });

  it("rewrites formula operands in conditional format rules during structural row inserts", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "2");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.setCellInput(sheetId, 0, 1, "1");
    engine.setCellInput(sheetId, 1, 1, "3");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });

    expect(session.conditionalFormats.addRule(
      {
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=B1-1" },
      },
      { textColor: "#123456" },
    )).toBe(true);

    expect(effectiveFormat(engine, session, 0, 0)?.textColor).toBe("#123456");
    expect(effectiveFormat(engine, session, 1, 0)?.textColor).toBeUndefined();

    expect(engine.insertRows(sheetId, 0)).toBe(true);

    const rule = engine.getState().sheets[sheetId].conditionalFormats?.[0];
    expect(rule?.ranges).toEqual([
      { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
    ]);
    expect(rule?.condition).toEqual({
      type: "cellValue",
      operator: "greaterThan",
      value: { kind: "formula", formula: "=B2-1" },
    });
    expect(effectiveFormat(engine, session, 1, 0)?.textColor).toBe("#123456");
    expect(effectiveFormat(engine, session, 2, 0)?.textColor).toBeUndefined();
  });

  it("rewrites visual-rule formulas during structural column inserts", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });

    expect(session.conditionalFormats.addRule(
      {
        type: "colorScale",
        minColor: "#f8696b",
        min: { type: "formula", value: { kind: "formula", formula: "=A1" } },
        maxColor: "#63be7b",
        max: { type: "formula", value: { kind: "formula", formula: "=B1" } },
      },
      {},
    )).toBe(true);
    expect(session.conditionalFormats.addRule(
      {
        type: "iconSet",
        iconSet: "3Arrows",
        thresholds: [
          { type: "formula", value: { kind: "formula", formula: "=A1" } },
          { type: "percent", value: { kind: "formula", formula: "=B1" }, inclusive: false },
        ],
      },
      {},
    )).toBe(true);
    expect(session.conditionalFormats.addRule(
      {
        type: "dataBar",
        color: "#4f86f7",
        min: { type: "formula", value: { kind: "formula", formula: "=A1-1" } },
        max: { type: "formula", value: { kind: "formula", formula: "=B1+1" } },
      },
      {},
    )).toBe(true);

    expect(engine.insertColumns(sheetId, 0)).toBe(true);

    const rules = engine.getState().sheets[sheetId].conditionalFormats ?? [];
    const colorScaleRule = rules.find((rule) => rule.condition.type === "colorScale");
    const dataBarRule = rules.find((rule) => rule.condition.type === "dataBar");
    const iconSetRule = rules.find((rule) => rule.condition.type === "iconSet");

    expect(colorScaleRule?.ranges).toEqual([
      { start: { row: 0, col: 1 }, end: { row: 1, col: 1 } },
    ]);
    expect(colorScaleRule?.condition).toEqual({
      type: "colorScale",
      minColor: "#f8696b",
      min: { type: "formula", value: { kind: "formula", formula: "=B1" } },
      maxColor: "#63be7b",
      max: { type: "formula", value: { kind: "formula", formula: "=C1" } },
    });
    expect(dataBarRule?.ranges).toEqual([
      { start: { row: 0, col: 1 }, end: { row: 1, col: 1 } },
    ]);
    expect(dataBarRule?.condition).toEqual({
      type: "dataBar",
      color: "#4f86f7",
      min: { type: "formula", value: { kind: "formula", formula: "=B1-1" } },
      max: { type: "formula", value: { kind: "formula", formula: "=C1+1" } },
    });
    expect(iconSetRule?.ranges).toEqual([
      { start: { row: 0, col: 1 }, end: { row: 1, col: 1 } },
    ]);
    expect(iconSetRule?.condition).toEqual({
      type: "iconSet",
      iconSet: "3Arrows",
      thresholds: [
        { type: "formula", value: { kind: "formula", formula: "=B1" } },
        { type: "percent", value: { kind: "formula", formula: "=C1" }, inclusive: false },
      ],
    });
  });

  it("rewrites cross-sheet conditional formulas and preserves rules when refs become #REF!", () => {
    const { engine, session } = createHarness();
    const sheet1Id = activeSheetId(session);

    engine.setCellInput(sheet1Id, 0, 0, "1");
    session.sheets.addSheet();
    const sheet2Id = activeSheetId(session);

    engine.setCellInput(sheet2Id, 0, 0, "x");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
    expect(session.conditionalFormats.addRule(
      { type: "formula", formula: "=Sheet1!A1>0" },
      { bgColor: "#fce8e6" },
    )).toBe(true);

    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#fce8e6");
    expect(engine.deleteRows(sheet1Id, 0)).toBe(true);

    const rule = engine.getState().sheets[sheet2Id].conditionalFormats?.[0];
    expect(rule?.condition).toEqual({
      type: "formula",
      formula: "=#REF!>0",
    });
    expect(engine.getState().sheets[sheet2Id].conditionalFormats).toHaveLength(1);
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBeUndefined();
  });

  it("persists and restores conditional formatting rules", () => {
    let saved: PersistedState | undefined;
    const persistence: PersistenceAdapter = {
      load: () => saved ?? null,
      save: (state) => {
        saved = JSON.parse(JSON.stringify(state)) as PersistedState;
      },
    };
    const { engine, session } = createHarness({ persistence });
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "7");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
    session.conditionalFormats.addGreaterThanRule(5, { bgColor: "#fce8e6" });

    if (!saved) throw new Error("Expected conditional formatting state to be persisted");
    const savedState = saved;
    expect(savedState.sheets[sheetId].conditionalFormats).toHaveLength(1);

    const restoredEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
    });
    const restoredSession = new SpreadsheetSession(restoredEngine);

    expect(effectiveFormat(restoredEngine, restoredSession, 0, 0)?.bgColor).toBe("#fce8e6");
  });
});
