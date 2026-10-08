import {expect, it} from "vitest";
import {FULL_PRESET_FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {buildDateSerial} from "@msheet/core/temporal";
import {createWorkbookSession} from "../workbook-session";
import {createWorkbookDataValidationEditor} from "../workbook-data-validation-editor";

const sheetId = "sheet-1";
const setup = (endRow = 4) => {
  const session = createWorkbookSession({rows: 20, cols: 8, formulaFunctionPacks: FULL_PRESET_FORMULA_FUNCTION_PACKS}, () => {});
  session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: endRow, col: 0}}]});
  const write = (row: number, input: string) => session.execute({kind: "cells.write", sheetId, writes: [{row, col: 0, input}]});
  return {session, editor: createWorkbookDataValidationEditor(session), write};
};

it("authors German grouped decimal bounds and enforces localized numeric inputs", async () => {
  const {session, editor, write} = setup();
  try {
    await session.execute({kind: "workbook.setSettings", settings: {locale: "de-DE", decimalSeparator: ",", thousandsSeparator: "."}});
    expect(await editor.dispatchCommand({kind: "applyNumericRule", mode: "decimal", operator: "between",
      operand: "1.000,5", operand2: "2.000,5", allowBlank: false})).toEqual({ok: true, changed: true});
    expect(editor.read()).toMatchObject({numericOperandText: "1000,5", numericOperand2Text: "2000,5",
      activeRule: {id: "rule-1", condition: {operand: {kind: "literal", value: 1000.5}, operand2: {kind: "literal", value: 2000.5}}}});
    expect((await write(0, "1.234,5")).status).toBe("committed");
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("1234,5");
    for (const [index, input] of ["", "not a number", "01/01/2026", "TRUE"].entries()) {
      const before = session.snapshot().workbook.document();
      expect(await write(index + 1, input)).toMatchObject({status: "rejected", code: "dataValidation", validation: [{constraint: "decimal", behavior: "reject"}]});
      expect(session.snapshot().workbook.document()).toEqual(before);
    }
    session.select(sheetId, {activeCell: {row: 5, col: 0}, ranges: [{start: {row: 5, col: 0}, end: {row: 5, col: 0}}]});
    expect(await createWorkbookDataValidationEditor(session).dispatchCommand({kind: "applyNumericRule", mode: "wholeNumber",
      operator: "greaterThanOrEqual", operand: "1"})).toEqual({ok: true, changed: true});
    expect((await write(5, "2")).status).toBe("committed");
    expect(await write(5, "2,5")).toMatchObject({status: "rejected", code: "dataValidation", validation: [{constraint: "wholeNumber"}]});
  } finally {session.dispose();}
});

it("authors British date bounds and preserves the rule when given a time as a date bound", async () => {
  const {session, editor, write} = setup();
  try {
    await session.execute({kind: "workbook.setSettings", settings: {locale: "en-GB", dateOrderPreference: "dmy"}});
    expect(await editor.dispatchCommand({kind: "applyNumericRule", mode: "date", operator: "between",
      operand: "01/08/2026", operand2: "=DATE(2026,8,31)", allowBlank: false})).toEqual({ok: true, changed: true});
    expect(editor.read()).toMatchObject({numericOperandText: "1/8/2026", numericOperand2Text: "=DATE(2026,8,31)",
      activeRule: {id: "rule-1", condition: {operand: {kind: "literal", value: buildDateSerial(2026, 8, 1)},
        operand2: {kind: "formula", formula: "=DATE(2026,8,31)"}}}});
    expect((await write(0, "15/08/2026")).status).toBe("committed");
    expect((await write(1, "=DATE(2026,8,20)")).status).toBe("committed");
    for (const [index, input] of ["01/09/2026", "12:00:00", "not a date"].entries())
      expect(await write(index + 2, input)).toMatchObject({status: "rejected", code: "dataValidation", validation: [{constraint: "date"}]});
    const before = session.snapshot().workbook.document();
    session.select(sheetId, {activeCell: {row: 5, col: 0}, ranges: [{start: {row: 5, col: 0}, end: {row: 5, col: 0}}]});
    expect(await createWorkbookDataValidationEditor(session).dispatchCommand({kind: "applyNumericRule", mode: "date", operator: "equal", operand: "12:00:00"}))
      .toEqual({ok: false, code: "invalidRule"});
    expect(session.snapshot().workbook.document()).toEqual(before);
    const document = JSON.parse(JSON.stringify(before));
    expect(document.sheets[sheetId].dataValidationRules[0].condition).toMatchObject({kind: "number", mode: "date",
      operand: {kind: "literal", value: buildDateSerial(2026, 8, 1)}, operand2: {kind: "formula", formula: "=DATE(2026,8,31)"}});
  } finally {session.dispose();}
});

it("authors time bounds and preserves exact formula precision and invalid-draft history", async () => {
  const {session, editor, write} = setup(3);
  try {
    const initial = session.snapshot().workbook.document();
    expect(await editor.dispatchCommand({kind: "applyNumericRule", mode: "time", operator: "between",
      operand: "09:00:00", operand2: "=TIME(17,0,0)", allowBlank: false})).toEqual({ok: true, changed: true});
    const authored = session.snapshot().workbook.document();
    expect(editor.read()).toMatchObject({numericOperandText: "9:00:00 AM", numericOperand2Text: "=TIME(17,0,0)",
      activeRule: {id: "rule-1", condition: {operand: {kind: "literal", value: 9 / 24}, operand2: {kind: "formula", formula: "=TIME(17,0,0)"}}}});
    expect(await editor.dispatchCommand({kind: "applyNumericRule", mode: "time", operator: "equal", operand: "2026-08-09"}))
      .toEqual({ok: false, code: "invalidRule"});
    expect(session.snapshot().workbook.document()).toEqual(authored);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(initial);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(authored);
    expect((await write(0, "12:30:00")).status).toBe("committed");
    expect((await write(1, "=TIME(12,30,0)")).status).toBe("committed");
    expect(await write(2, "18:00:00")).toMatchObject({status: "rejected", code: "dataValidation", validation: [{constraint: "time"}]});
    expect(await write(3, "08/09/2026")).toMatchObject({status: "rejected", code: "dataValidation", validation: [{constraint: "time"}]});
    session.select(sheetId, {activeCell: {row: 4, col: 0}, ranges: [{start: {row: 4, col: 0}, end: {row: 4, col: 0}}]});
    const warningEditor = createWorkbookDataValidationEditor(session);
    expect(await warningEditor.dispatchCommand({kind: "applyNumericRule", mode: "time", operator: "equal",
      operand: "=TIME(12,34,56)", invalidBehavior: "warn"})).toEqual({ok: true, changed: true});
    expect(warningEditor.read()?.activeRule?.id).toBe("rule-2");
    const exact = await write(4, "=TIME(12,34,56)");
    expect(exact.status).toBe("committed");
    expect(exact.validation?.length ?? 0).toBe(0);
    expect(await write(4, "12:34:55")).toMatchObject({status: "committed", validation: [{behavior: "warn", constraint: "time"}]});
    const beforeInvalid = session.snapshot().workbook.document();
    session.select(sheetId, {activeCell: {row: 5, col: 0}, ranges: [{start: {row: 5, col: 0}, end: {row: 5, col: 0}}]});
    expect(await createWorkbookDataValidationEditor(session).dispatchCommand({kind: "applyNumericRule", mode: "time", operator: "equal", operand: "2026-08-09"}))
      .toEqual({ok: false, code: "invalidRule"});
    expect(session.snapshot().workbook.document()).toEqual(beforeInvalid);
  } finally {session.dispose();}
});
