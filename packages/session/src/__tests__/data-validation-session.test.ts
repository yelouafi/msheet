import { describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import { buildDateSerial, buildTimeSerial } from "@msheet/core/temporal";
import { SpreadsheetSession } from "../SpreadsheetSession";

describe("data validation session", () => {
  it("applies a list rule, exposes dropdown options, and supports undo", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 10, cols: 6 });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    session.selection.setRange({ row: 1, col: 1 }, { row: 3, col: 1 });

    const applied = session.dataValidation.dispatchCommand({
      kind: "applyListRule",
      values: ["Open", "Closed"],
      allowBlank: false,
      inputMessage: { title: "Status", message: "Choose Open or Closed." },
    });
    expect(applied).toMatchObject({ ok: true, ruleId: "dv-1" });
    expect(session.dataValidation.getSelectionViewModel().activeRule).toMatchObject({
      condition: { kind: "list", values: ["Open", "Closed"] },
      ranges: [{ start: { row: 1, col: 1 }, end: { row: 3, col: 1 } }],
    });

    const dropdown = session.dataValidation.getDropdownReadModel(sheetId, { row: 2, col: 1 });
    expect(dropdown?.options).toMatchObject([
      { label: "Open", selected: false },
      { label: "Closed", selected: false },
    ]);
    expect(dropdown?.options[1]?.command).toEqual({
      kind: "selectListValue",
      sheetId,
      coord: { row: 2, col: 1 },
      value: "Closed",
    });
    expect(dropdown?.inputMessage).toEqual({
      title: "Status",
      message: "Choose Open or Closed.",
    });

    expect(session.dataValidation.dispatchCommand(dropdown!.options[1]!.command)).toEqual({
      ok: true,
      changed: true,
    });
    expect(engine.getCellData(sheetId, 2, 1)?.input).toBe("Closed");

    session.undo();
    expect(engine.getCellData(sheetId, 2, 1)).toBeUndefined();
    session.undo();
    expect(engine.getDataValidationRules(sheetId)).toEqual([]);
  });

  it("keeps rejected editor input open with a semantic error", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 10, cols: 6 });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      values: ["Yes", "No"],
      errorMessage: { message: "Choose Yes or No." },
    });
    expect(engine.getDataValidationResult(sheetId, { row: 0, col: 0 }, "Maybe")).toMatchObject({
      valid: false,
      behavior: "reject",
    });

    session.editor.startEditing("Maybe");
    expect(session.getState().editValue).toBe("Maybe");
    expect(engine.setCellInput(sheetId, 0, 0, "Maybe")).toMatchObject({
      ok: false,
      error: { code: "dataValidation" },
    });
    expect(session.editor.commitEditAndMove(1, 0)).toBe(false);
    expect(session.getState()).toMatchObject({
      editingCell: { row: 0, col: 0 },
      editValidationError: "Choose Yes or No.",
    });

    session.editor.setEditValue("Yes");
    expect(session.editor.commitEdit()).toBe(true);
    expect(session.getState()).toMatchObject({
      editingCell: null,
      editValidationError: null,
    });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("Yes");
  });

  it("presents warn-mode feedback without blocking the edit", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 10, cols: 6 });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 1, col: 1 }, end: { row: 1, col: 1 } }],
      values: ["North"],
      invalidBehavior: "warn",
      errorMessage: { message: "Use North when possible." },
    });

    session.selection.setActiveCell({ row: 1, col: 1 });
    session.editor.startEditing("West");
    expect(session.editor.commitEdit()).toBe(true);
    expect(engine.getCellData(sheetId, 1, 1)?.input).toBe("West");
    expect(session.dataValidation.getFeedbackReadModel()).toEqual({
      kind: "warning",
      message: "Use North when possible.",
      sheetId,
      coord: { row: 1, col: 1 },
    });

    expect(session.dataValidation.selectListValue(
      sheetId,
      { row: 1, col: 1 },
      "North",
    )).toEqual({ ok: true, changed: true });
    expect(session.dataValidation.getFeedbackReadModel()).toBeNull();
  });

  it("applies, reads, toggles, and histories checkbox values", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 10, cols: 6 });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 3, 1, "=TRUE");
    session.selection.setRange({ row: 1, col: 1 }, { row: 3, col: 1 });

    expect(session.dataValidation.dispatchCommand({
      kind: "applyCheckboxRule",
      allowBlank: true,
      invalidBehavior: "allow",
    })).toMatchObject({ ok: true, ruleId: "dv-1" });
    expect(session.dataValidation.getCheckboxReadModel(sheetId, { row: 1, col: 1 })).toMatchObject({
      state: "blank",
      value: null,
      toggleCommand: { kind: "toggleCheckbox", sheetId, coord: { row: 1, col: 1 } },
    });

    expect(session.dataValidation.toggleCheckbox(sheetId, { row: 1, col: 1 })).toEqual({ ok: true, changed: true });
    expect(engine.getCellData(sheetId, 1, 1)?.value).toBe(true);
    expect(session.dataValidation.getCheckboxReadModel(sheetId, { row: 1, col: 1 })?.state).toBe("checked");
    session.undo();
    expect(session.dataValidation.getCheckboxReadModel(sheetId, { row: 1, col: 1 })?.state).toBe("blank");
    session.redo();
    expect(session.dataValidation.getCheckboxReadModel(sheetId, { row: 1, col: 1 })?.state).toBe("checked");
    expect(session.dataValidation.toggleCheckbox(sheetId, { row: 1, col: 1 })).toEqual({ ok: true, changed: true });
    expect(session.dataValidation.getCheckboxReadModel(sheetId, { row: 1, col: 1 })?.state).toBe("unchecked");

    engine.setCellInput(sheetId, 2, 1, "invalid");
    expect(session.dataValidation.getCheckboxReadModel(sheetId, { row: 2, col: 1 })?.state).toBe("invalid");
    expect(session.dataValidation.toggleCheckbox(sheetId, { row: 2, col: 1 })).toEqual({ ok: false, code: "notCheckbox" });
    expect(session.dataValidation.getCheckboxReadModel(sheetId, { row: 3, col: 1 })).toMatchObject({
      input: "=TRUE",
      state: "invalid",
      value: null,
    });
    expect(session.dataValidation.toggleCheckbox(sheetId, { row: 3, col: 1 })).toEqual({ ok: false, code: "notCheckbox" });
  });

  it("keeps checkbox editor, paste, and clear validation atomic", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 10, cols: 6 });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    engine.addBooleanDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
      allowBlank: false,
      invalidBehavior: "reject",
    });

    session.selection.setActiveCell({ row: 0, col: 0 });
    expect(session.editor.startEditing("TRUE")).toBeUndefined();
    expect(session.editor.commitEdit()).toBe(true);
    expect(engine.getCellData(sheetId, 0, 0)?.value).toBe(true);

    session.editor.startEditing("maybe");
    expect(session.editor.commitEdit()).toBe(false);
    expect(session.getState()).toMatchObject({
      editingCell: { row: 0, col: 0 },
      editValidationError: "Enter TRUE or FALSE.",
      editValidationMessageCode: "booleanError",
    });

    session.editor.cancelEdit();
    session.selection.setActiveCell({ row: 1, col: 0 });
    expect(session.clipboard.pasteText("maybe")).toMatchObject({ ok: false, error: { code: "dataValidation" } });
    expect(engine.getCellData(sheetId, 1, 0)).toBeUndefined();

    session.selection.setActiveCell({ row: 0, col: 0 });
    expect(session.toolbar.clearSelection()).toMatchObject({ ok: false, error: { code: "dataValidation" } });
    expect(engine.getCellData(sheetId, 0, 0)?.value).toBe(true);

    engine.clearDataValidationRules(sheetId, [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }]);
    engine.addBooleanDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
      allowBlank: false,
      invalidBehavior: "warn",
    });
    expect(session.toolbar.clearSelection()).toMatchObject({ ok: true, warnings: [{ code: "dataValidationWarning" }] });
    expect(session.dataValidation.getFeedbackReadModel()).toMatchObject({
      messageCode: "booleanWarning",
    });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("");
  });

  it("keeps a rejected edit open when a double-click starts another edit", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 10, cols: 6 });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      values: ["Yes"],
      errorMessage: { message: "Choose Yes." },
    });

    session.selection.setActiveCell({ row: 0, col: 0 });
    session.editor.startEditing("Maybe");
    expect(session.editor.doubleClickCell({ row: 1, col: 1 })).toBe(false);
    expect(session.getState()).toMatchObject({
      editingCell: { row: 0, col: 0 },
      editValue: "Maybe",
      editValidationError: "Choose Yes.",
    });
  });

  it("propagates rejected writes through replace and values-only paste", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 10, cols: 6 });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 0, 0, "old");
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      values: ["old"],
    });
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
      values: ["allowed"],
    });

    const replaced = session.find.replaceAll({ query: "old", replacement: "new" });
    expect(replaced).toMatchObject({
      ok: false,
      code: "dataValidation",
      error: { code: "dataValidation", coord: { row: 0, col: 0 } },
    });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("old");

    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.copy();
    session.selection.setActiveCell({ row: 0, col: 1 });
    const pasted = session.clipboard.pasteSpecial("values");
    expect(pasted).toMatchObject({
      ok: false,
      error: { code: "dataValidation", coord: { row: 0, col: 1 } },
    });
    expect(engine.getCellData(sheetId, 0, 1)).toBeUndefined();

    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.copy();
    session.selection.setActiveCell({ row: 0, col: 1 });
    expect(session.toolbar.dispatch({ kind: "pasteSpecial", mode: "values" })).toMatchObject({
      handled: false,
      writeResult: { ok: false, error: { code: "dataValidation" } },
    });

    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 1, col: 1 }, end: { row: 1, col: 1 } }],
      values: ["allowed"],
      invalidBehavior: "warn",
      errorMessage: { message: "Paste uses a non-standard value." },
    });
    session.selection.setActiveCell({ row: 1, col: 1 });
    expect(session.toolbar.dispatch({ kind: "pasteSpecial", mode: "values" })).toMatchObject({
      handled: true,
      writeResult: {
        ok: true,
        warnings: [{ code: "dataValidationWarning" }],
      },
    });
    expect(session.dataValidation.getFeedbackReadModel()).toMatchObject({
      kind: "warning",
      message: "Paste uses a non-standard value.",
    });
  });

  it("parses source ranges in session and exposes live range and named-range dropdowns", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 12, cols: 8 });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 0, 4, "Open");
    engine.setCellInput(sheetId, 1, 4, "Closed");

    expect(session.dataValidation.parseRangeText(sheetId, "E1:E2")).toEqual({
      start: { row: 0, col: 4 },
      end: { row: 1, col: 4 },
    });
    session.selection.setActiveCell({ row: 3, col: 0 });
    expect(session.dataValidation.dispatchCommand({
      kind: "applyListRule",
      source: {
        kind: "range",
        sheetId,
        range: { start: { row: 0, col: 4 }, end: { row: 1, col: 4 } },
      },
    })).toMatchObject({ ok: true });
    expect(session.dataValidation.getDropdownReadModel(sheetId, { row: 3, col: 0 })?.options)
      .toMatchObject([{ value: "Open" }, { value: "Closed" }]);
    session.undo();
    expect(engine.getDataValidationRule(sheetId, { row: 3, col: 0 })).toBeNull();
    session.redo();
    const sourceRule = engine.getDataValidationRule(sheetId, { row: 3, col: 0 });
    expect(sourceRule?.condition.kind).toBe("list");
    if (!sourceRule || sourceRule.condition.kind !== "list") throw new Error("Expected a list validation rule");
    expect(sourceRule.condition.source).toMatchObject({
      kind: "range",
      sheetId,
    });

    engine.defineNamedRange("Statuses", {
      sheetId,
      start: { row: 0, col: 4 },
      end: { row: 1, col: 4 },
    });
    session.selection.setActiveCell({ row: 4, col: 0 });
    expect(session.dataValidation.dispatchCommand({
      kind: "applyListRule",
      source: { kind: "namedRange", name: "Statuses" },
    })).toMatchObject({ ok: true });
    expect(session.dataValidation.getDropdownReadModel(sheetId, { row: 4, col: 0 })?.options)
      .toMatchObject([{ value: "Open" }, { value: "Closed" }]);

    engine.setCellInput(sheetId, 0, 4, "In progress");
    expect(session.dataValidation.getDropdownReadModel(sheetId, { row: 4, col: 0 })?.options[0]?.value)
      .toBe("In progress");
  });

  it("authors localized numeric rules with undo and enforces editor and paste writes", () => {
    const engine = new SpreadsheetEngine({
      persistence: null,
      rows: 10,
      cols: 6,
      locale: "fr-FR",
      decimalSeparator: ",",
      thousandsSeparator: " ",
    });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 0 });

    expect(session.dataValidation.dispatchCommand({
      kind: "applyNumericRule",
      mode: "decimal",
      operator: "between",
      operand: "1,5",
      operand2: "2,5",
      invalidBehavior: "reject",
      allowBlank: false,
    })).toMatchObject({ ok: true, ruleId: "dv-1" });
    expect(session.dataValidation.getSelectionViewModel()).toMatchObject({
      numericOperandText: "1,5",
      numericOperand2Text: "2,5",
      activeRule: {
        condition: {
          kind: "number",
          mode: "decimal",
          operator: "between",
          operand: { kind: "literal", value: 1.5 },
          operand2: { kind: "literal", value: 2.5 },
        },
      },
    });

    session.editor.startEditing("3,5");
    expect(session.editor.commitEdit()).toBe(false);
    expect(session.getState()).toMatchObject({
      editingCell: { row: 0, col: 0 },
      editValidationMessageCode: "decimalError",
    });
    session.editor.setEditValue("=1+1");
    expect(session.editor.commitEdit()).toBe(true);
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("=1+1");

    session.selection.setActiveCell({ row: 1, col: 0 });
    expect(session.clipboard.pasteText("2,25")).toMatchObject({ ok: true });
    session.selection.setActiveCell({ row: 2, col: 0 });
    expect(session.clipboard.pasteText("text")).toMatchObject({
      ok: false,
      error: { code: "dataValidation", messageCode: "decimalError" },
    });

    session.undo();
    expect(engine.getCellData(sheetId, 1, 0)).toBeUndefined();
    session.undo();
    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
    session.undo();
    expect(engine.getDataValidationRules(sheetId)).toEqual([]);
    session.redo();
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition)
      .toMatchObject({ kind: "number", mode: "decimal" });
  });

  it("authors text-length rules with formula values, clipboard validation, and undo", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 10, cols: 6 });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });

    expect(session.dataValidation.dispatchCommand({
      kind: "applyNumericRule",
      mode: "textLength",
      operator: "between",
      operand: "2",
      operand2: "4",
      allowBlank: false,
    })).toMatchObject({ ok: true, ruleId: "dv-1" });
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 1 })).not.toBeNull();
    expect(session.dataValidation.getSelectionViewModel()).toMatchObject({
      numericOperandText: "2",
      numericOperand2Text: "4",
      activeRule: {
        condition: {
          kind: "number",
          mode: "textLength",
          operator: "between",
          operand: { kind: "literal", value: 2 },
          operand2: { kind: "literal", value: 4 },
        },
      },
    });

    session.editor.startEditing('="abc"');
    expect(session.editor.commitEdit()).toBe(true);
    session.editor.startEditing('="a"');
    expect(session.editor.commitEdit()).toBe(false);
    expect(session.getState()).toMatchObject({
      editValidationMessageCode: "textLengthError",
      editingCell: { row: 0, col: 0 },
    });
    session.editor.cancelEdit();
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 1 })).not.toBeNull();

    session.selection.setActiveCell({ row: 0, col: 1 });
    expect(engine.getDataValidationResult(sheetId, { row: 0, col: 1 }, "abcde")).toMatchObject({
      valid: false,
      behavior: "reject",
    });
    expect(session.clipboard.pasteText("abc")).toMatchObject({ ok: true });
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 1 })).not.toBeNull();
    expect(session.clipboard.pasteText("abcde")).toMatchObject({
      ok: false,
      error: { code: "dataValidation", messageCode: "textLengthError" },
    });

    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.copy();
    session.selection.setActiveCell({ row: 2, col: 0 });
    expect(session.clipboard.pasteSpecial("validation")).toMatchObject({ ok: true });
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })?.condition)
      .toMatchObject({ kind: "number", mode: "textLength", operand: { kind: "literal", value: 2 } });

    session.undo();
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })).toBeNull();
    session.undo();
    expect(engine.getCellData(sheetId, 0, 1)).toBeUndefined();
    session.undo();
    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
    session.undo();
    expect(engine.getDataValidationRules(sheetId)).toEqual([]);
  });

  it("authors locale-aware date and time rules and reopens their literal operands", () => {
    const engine = new SpreadsheetEngine({
      persistence: null,
      rows: 10,
      cols: 6,
      locale: "fr-FR",
      dateOrderPreference: "dmy",
    });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });

    expect(session.dataValidation.dispatchCommand({
      kind: "applyNumericRule",
      mode: "date",
      operator: "between",
      operand: "01/08/2026",
      operand2: "31/08/2026",
      allowBlank: false,
    })).toMatchObject({ ok: true, ruleId: "dv-1" });
    expect(session.dataValidation.getSelectionViewModel()).toMatchObject({
      numericOperandText: "1/8/2026",
      numericOperand2Text: "31/8/2026",
      activeRule: {
        condition: {
          kind: "number",
          mode: "date",
          operand: { kind: "literal", value: buildDateSerial(2026, 8, 1) },
          operand2: { kind: "literal", value: buildDateSerial(2026, 8, 31) },
        },
      },
    });

    session.editor.startEditing("15/08/2026");
    expect(session.editor.commitEdit()).toBe(true);
    session.selection.setActiveCell({ row: 1, col: 0 });
    session.editor.startEditing("01/09/2026");
    expect(session.editor.commitEdit()).toBe(false);
    expect(session.getState()).toMatchObject({
      editingCell: { row: 1, col: 0 },
      editValidationMessageCode: "dateError",
    });
    session.editor.cancelEdit();

    session.selection.setActiveCell({ row: 2, col: 0 });
    expect(session.dataValidation.dispatchCommand({
      kind: "applyNumericRule",
      mode: "time",
      operator: "between",
      operand: "09:00:00",
      operand2: "17:00:00",
    })).toMatchObject({ ok: true, ruleId: "dv-2" });
    expect(session.dataValidation.getSelectionViewModel()).toMatchObject({
      numericOperandText: "9:00:00",
      numericOperand2Text: "17:00:00",
      activeRule: {
        condition: {
          kind: "number",
          mode: "time",
          operand: { kind: "literal", value: buildTimeSerial(9, 0, 0) },
          operand2: { kind: "literal", value: buildTimeSerial(17, 0, 0) },
        },
      },
    });
    expect(session.clipboard.pasteText("12:30:00")).toMatchObject({ ok: true });
    expect(session.clipboard.pasteText("18:00:00")).toMatchObject({
      ok: false,
      error: { code: "dataValidation", messageCode: "timeError" },
    });

    session.undo();
    expect(engine.getCellData(sheetId, 2, 0)).toBeUndefined();
    session.undo();
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })).toBeNull();
  });

  it("keeps locale-formatted numeric operands ASCII-safe when reopening and reapplying", () => {
    const engine = new SpreadsheetEngine({
      persistence: null,
      rows: 10,
      cols: 6,
      locale: "ar-EG",
    });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      mode: "decimal",
      operator: "between",
      operand: 1.5,
      operand2: 2.5,
    });

    const readModel = session.dataValidation.getSelectionViewModel();
    expect(readModel.numericOperandText).toBe("1٫5");
    expect(readModel.numericOperand2Text).toBe("2٫5");
    expect(readModel.numericOperandText).not.toMatch(/[٠-٩]/);
    expect(session.dataValidation.dispatchCommand({
      kind: "applyNumericRule",
      mode: "decimal",
      operator: "between",
      operand: readModel.numericOperandText!,
      operand2: readModel.numericOperand2Text!,
    })).toMatchObject({ ok: true });
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition).toMatchObject({
      kind: "number",
      operand: { kind: "literal", value: 1.5 },
      operand2: { kind: "literal", value: 2.5 },
    });
  });

  it("reapplies Arabic-localized date operands without changing their serials", () => {
    const engine = new SpreadsheetEngine({
      persistence: null,
      rows: 10,
      cols: 6,
      locale: "ar-EG",
      dateOrderPreference: "dmy",
    });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      mode: "date",
      operator: "between",
      operand: "01/08/2026",
      operand2: "31/08/2026",
    })).toBe("dv-1");

    const readModel = session.dataValidation.getSelectionViewModel();
    expect(readModel.numericOperandText).toContain("2026");
    expect(session.dataValidation.dispatchCommand({
      kind: "applyNumericRule",
      mode: "date",
      operator: "between",
      operand: readModel.numericOperandText!,
      operand2: readModel.numericOperand2Text!,
    })).toMatchObject({ ok: true });
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition)
      .toMatchObject({
        mode: "date",
        operand: { kind: "literal", value: buildDateSerial(2026, 8, 1) },
        operand2: { kind: "literal", value: buildDateSerial(2026, 8, 31) },
      });
  });

  it("authors and localizes formula-backed numeric operands", () => {
    const engine = new SpreadsheetEngine({
      persistence: null,
      rows: 10,
      cols: 6,
      locale: "fr-FR",
      functionLanguage: "fr",
      decimalSeparator: ",",
    });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    expect(session.dataValidation.dispatchCommand({
      kind: "applyNumericRule",
      mode: "decimal",
      operator: "greaterThanOrEqual",
      operand: "=SOMME(B1;1)",
    })).toMatchObject({ ok: true });

    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition)
      .toMatchObject({
        operand: { kind: "formula", formula: "=SUM(B1,1)" },
        formulaAnchor: { row: 0, col: 0 },
      });
    expect(session.dataValidation.getSelectionViewModel().numericOperandText)
      .toBe("=SOMME(B1;1)");

    session.clipboard.copy();
    session.selection.setActiveCell({ row: 0, col: 3 });
    expect(session.clipboard.pasteSpecial("validation")).toMatchObject({ ok: true });
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 3 })?.condition)
      .toMatchObject({
        operand: { kind: "formula", formula: "=SUM(E1,1)" },
        formulaAnchor: { row: 0, col: 3 },
      });
  });

  it("authors, localizes, copies, and histories custom-formula validation", () => {
    const engine = new SpreadsheetEngine({
      persistence: null,
      rows: 10,
      cols: 8,
      locale: "fr-FR",
      functionLanguage: "fr",
      decimalSeparator: ",",
    });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });

    expect(session.dataValidation.dispatchCommand({
      kind: "applyCustomFormulaRule",
      formula: '=ET(A1>0;B1="oui")',
      allowBlank: false,
    })).toMatchObject({ ok: true, ruleId: "dv-1" });
    expect(engine.getDataValidationRule(sheetId, { row: 1, col: 0 })?.condition)
      .toEqual({
        kind: "customFormula",
        formula: '=AND(A1>0,B1="oui")',
        formulaAnchor: { row: 0, col: 0 },
      });
    expect(session.dataValidation.getSelectionViewModel().customFormulaText)
      .toBe('=ET(A1>0;B1="oui")');

    session.clipboard.copy();
    session.selection.setActiveCell({ row: 0, col: 3 });
    expect(session.clipboard.pasteSpecial("validation")).toMatchObject({ ok: true });
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 3 })?.condition)
      .toEqual({
        kind: "customFormula",
        formula: '=AND(D1>0,E1="oui")',
        formulaAnchor: { row: 0, col: 3 },
      });

    session.undo();
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 3 })).toBeNull();
    session.redo();
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 3 })?.condition.kind)
      .toBe("customFormula");
  });

  it("enforces custom formulas through editor, paste, and clear writes", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 10, cols: 6 });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    expect(engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
      formula: "=A1>0",
      allowBlank: false,
    })).toBe("dv-1");

    session.selection.setActiveCell({ row: 0, col: 0 });
    session.editor.startEditing("-1");
    expect(session.editor.commitEdit()).toBe(false);
    expect(session.getState()).toMatchObject({
      editingCell: { row: 0, col: 0 },
      editValidationMessageCode: "customFormulaError",
    });
    session.editor.setEditValue("2");
    expect(session.editor.commitEdit()).toBe(true);
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("2");

    session.selection.setActiveCell({ row: 1, col: 0 });
    expect(session.clipboard.pasteText("-2")).toMatchObject({
      ok: false,
      error: { code: "dataValidation", messageCode: "customFormulaError" },
    });
    session.selection.setActiveCell({ row: 0, col: 0 });
    expect(session.toolbar.clearSelection()).toMatchObject({
      ok: false,
      error: { code: "dataValidation", messageCode: "customFormulaError" },
    });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("2");

    session.undo();
    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
    session.redo();
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("2");
  });
});
