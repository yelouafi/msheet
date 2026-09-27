import {expect, it, vi} from "vitest";
import {buildDateSerial, buildTimeSerial} from "@msheet/core/temporal";
vi.mock("@msheet/workbook", () => {throw Error("Must not load the legacy workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use the current session");});
import {createWorkbookSession, createWorkbookDataValidationEditor} from "../runtime";

it("authors localized numeric rules with undo and enforces editor and paste writes", async () => {
  const session = createWorkbookSession({rows: 10, cols: 6}, error => {throw error;});
  try {
    await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR",
      decimalSeparator: ",",
      thousandsSeparator: " "}});

    const sheetId = session.snapshot().activeSheetId;
    session.select(sheetId, {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 2, col: 0 }}]});

    expect(await createWorkbookDataValidationEditor(session).dispatchCommand({
      kind: "applyNumericRule",
      mode: "decimal",
      operator: "between",
      operand: "1,5",
      operand2: "2,5",
      invalidBehavior: "reject",
      allowBlank: false,
    })).toMatchObject({ok: true, changed: true});
    expect(createWorkbookDataValidationEditor(session).read()).toMatchObject({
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

    session.beginEdit("3,5");
    expect((await session.commitEdit())?.status).toBe("rejected");
    expect(session.snapshot()).toMatchObject({
      editing: {cell: { row: 0, col: 0 }},
      validationFeedback: {kind: "error", issue: {constraint: "decimal"}},
    });
    session.setEditInput("=1+1");
    expect((await session.commitEdit())?.status).toBe("committed");
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("=1+1");

    session.select(sheetId, {activeCell: { row: 1, col: 0 }, ranges: [{start: { row: 1, col: 0 }, end: { row: 1, col: 0 }}]});
    expect(await session.pasteText("2,25")).toMatchObject({status: "committed"});
    session.select(sheetId, {activeCell: { row: 2, col: 0 }, ranges: [{start: { row: 2, col: 0 }, end: { row: 2, col: 0 }}]});
    expect(await session.pasteText("text")).toMatchObject({
      status: "rejected", code: "dataValidation",
    });
    expect(session.snapshot().validationFeedback).toMatchObject({kind: "error", issue: {constraint: "decimal"}});

    await session.undo();
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 0})).toBeUndefined();
    await session.undo();
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})).toBeUndefined();
    await session.undo();
    expect((session.snapshot().workbook.sheet(sheetId).dataValidationRules ?? [])).toEqual([]);
    await session.redo();
    expect((session.snapshot().workbook.dataValidation(sheetId, { row: 0, col: 0 })?.rule ?? null)?.condition)
      .toMatchObject({ kind: "number", mode: "decimal" });
  } finally {session.dispose();}
});

it("authors text-length rules with formula values, clipboard validation, and undo", async () => {
  const session = createWorkbookSession({rows: 10, cols: 6}, error => {throw error;});
  try {

    const sheetId = session.snapshot().activeSheetId;
    session.select(sheetId, {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 0, col: 1 }}]});

    expect(await createWorkbookDataValidationEditor(session).dispatchCommand({
      kind: "applyNumericRule",
      mode: "textLength",
      operator: "between",
      operand: "2",
      operand2: "4",
      allowBlank: false,
    })).toMatchObject({ok: true, changed: true});
    expect((session.snapshot().workbook.dataValidation(sheetId, { row: 0, col: 1 })?.rule ?? null)).not.toBeNull();
    expect(createWorkbookDataValidationEditor(session).read()).toMatchObject({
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

    session.beginEdit('="abc"');
    expect((await session.commitEdit())?.status).toBe("committed");
    session.beginEdit('="a"');
    expect((await session.commitEdit())?.status).toBe("rejected");
    expect(session.snapshot()).toMatchObject({
      validationFeedback: {kind: "error", issue: {constraint: "textLength"}},
      editing: {cell: { row: 0, col: 0 }},
    });
    session.cancelEdit();
    expect((session.snapshot().workbook.dataValidation(sheetId, { row: 0, col: 1 })?.rule ?? null)).not.toBeNull();

    session.select(sheetId, {activeCell: { row: 0, col: 1 }, ranges: [{start: { row: 0, col: 1 }, end: { row: 0, col: 1 }}]});
    expect(await session.pasteText("abc")).toMatchObject({status: "committed"});
    expect((session.snapshot().workbook.dataValidation(sheetId, { row: 0, col: 1 })?.rule ?? null)).not.toBeNull();
    const beforeRejectedPaste = session.snapshot();
    expect(await session.pasteText("abcde")).toMatchObject({
      status: "rejected", code: "dataValidation",
    });
    expect(session.snapshot().workbook).toBe(beforeRejectedPaste.workbook);
    expect(session.snapshot().history).toEqual(beforeRejectedPaste.history);
    expect(session.snapshot().validationFeedback).toMatchObject({kind: "error", issue: {constraint: "textLength"}});

    session.select(sheetId, {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 0, col: 0 }}]});
    session.copySelection();
    session.select(sheetId, {activeCell: { row: 2, col: 0 }, ranges: [{start: { row: 2, col: 0 }, end: { row: 2, col: 0 }}]});
    expect(await session.pasteSpecial({mode: "validation", operation: "none", transpose: false, skipBlanks: false})).toMatchObject({status: "committed"});
    expect((session.snapshot().workbook.dataValidation(sheetId, { row: 2, col: 0 })?.rule ?? null)?.condition)
      .toMatchObject({ kind: "number", mode: "textLength", operand: { kind: "literal", value: 2 } });

    await session.undo();
    expect((session.snapshot().workbook.dataValidation(sheetId, { row: 2, col: 0 })?.rule ?? null)).toBeNull();
    await session.undo();
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})).toBeUndefined();
    await session.undo();
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})).toBeUndefined();
    await session.undo();
    expect((session.snapshot().workbook.sheet(sheetId).dataValidationRules ?? [])).toEqual([]);
  } finally {session.dispose();}
});

it("authors locale-aware date and time rules and reopens their literal operands", async () => {
  const session = createWorkbookSession({rows: 10, cols: 6}, error => {throw error;});
  try {
    await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR",
      dateOrderPreference: "dmy"}});

    const sheetId = session.snapshot().activeSheetId;
    session.select(sheetId, {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 1, col: 0 }}]});

    expect(await createWorkbookDataValidationEditor(session).dispatchCommand({
      kind: "applyNumericRule",
      mode: "date",
      operator: "between",
      operand: "01/08/2026",
      operand2: "31/08/2026",
      allowBlank: false,
    })).toMatchObject({ok: true, changed: true});
    expect(createWorkbookDataValidationEditor(session).read()).toMatchObject({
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

    session.beginEdit("15/08/2026");
    expect((await session.commitEdit())?.status).toBe("committed");
    session.select(sheetId, {activeCell: { row: 1, col: 0 }, ranges: [{start: { row: 1, col: 0 }, end: { row: 1, col: 0 }}]});
    session.beginEdit("01/09/2026");
    expect((await session.commitEdit())?.status).toBe("rejected");
    expect(session.snapshot()).toMatchObject({
      editing: {cell: { row: 1, col: 0 }},
      validationFeedback: {kind: "error", issue: {constraint: "date"}},
    });
    session.cancelEdit();

    session.select(sheetId, {activeCell: { row: 2, col: 0 }, ranges: [{start: { row: 2, col: 0 }, end: { row: 2, col: 0 }}]});
    expect(await createWorkbookDataValidationEditor(session).dispatchCommand({
      kind: "applyNumericRule",
      mode: "time",
      operator: "between",
      operand: "09:00:00",
      operand2: "17:00:00",
    })).toMatchObject({ok: true, changed: true});
    expect(createWorkbookDataValidationEditor(session).read()).toMatchObject({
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
    expect(await session.pasteText("12:30:00")).toMatchObject({status: "committed"});
    expect(await session.pasteText("18:00:00")).toMatchObject({
      status: "rejected", code: "dataValidation",
    });
    expect(session.snapshot().validationFeedback).toMatchObject({kind: "error", issue: {constraint: "time"}});

    await session.undo();
    expect(session.snapshot().workbook.cell(sheetId, {row: 2, col: 0})).toBeUndefined();
    await session.undo();
    expect((session.snapshot().workbook.dataValidation(sheetId, { row: 2, col: 0 })?.rule ?? null)).toBeNull();
  } finally {session.dispose();}
});

it("enforces custom formulas through editor, paste, and clear writes", async () => {
  const session = createWorkbookSession({rows: 10, cols: 6}, error => {throw error;});
  try {

    const sheetId = session.snapshot().activeSheetId;
    session.goTo("A1:A2");
    expect(await createWorkbookDataValidationEditor(session).dispatchCommand({kind: "applyCustomFormulaRule",
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
      formula: "=A1>0",
      allowBlank: false,
    })).toEqual({ok: true, changed: true});

    session.select(sheetId, {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 0, col: 0 }}]});
    session.beginEdit("-1");
    expect((await session.commitEdit())?.status).toBe("rejected");
    expect(session.snapshot()).toMatchObject({
      editing: {cell: { row: 0, col: 0 }},
      validationFeedback: {kind: "error", issue: {constraint: "customFormula"}},
    });
    session.setEditInput("2");
    expect((await session.commitEdit())?.status).toBe("committed");
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("2");

    session.select(sheetId, {activeCell: { row: 1, col: 0 }, ranges: [{start: { row: 1, col: 0 }, end: { row: 1, col: 0 }}]});
    expect(await session.pasteText("-2")).toMatchObject({
      status: "rejected", code: "dataValidation",
    });
    expect(session.snapshot().validationFeedback).toMatchObject({kind: "error", issue: {constraint: "customFormula"}});
    session.select(sheetId, {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 0, col: 0 }}]});
    expect(await session.clearSelection("content")).toMatchObject({
      status: "rejected", code: "dataValidation",
    });
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("2");

    await session.undo();
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})).toBeUndefined();
    await session.redo();
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("2");
  } finally {session.dispose();}
});
