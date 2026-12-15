import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {createWorkbookDataValidationDraftCommand, parseWorkbookDataValidationOperand} from "../workbook-data-validation-draft";
const range = (row: number, end = row) => ({start: {row, col: 0}, end: {row: end, col: 0}});
it("normalizes localized numbers, dates, times and formulas using workbook settings", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10, formulaFunctionPacks: [aggregates]}, () => {});
  await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", dateOrderPreference: "dmy"}});
  const snapshot = session.snapshot();
  expect(parseWorkbookDataValidationOperand(snapshot, "1,5", "decimal")).toEqual({kind: "literal", value: 1.5});
  expect(parseWorkbookDataValidationOperand(snapshot, "31/12/2024", "date")).toMatchObject({kind: "literal"});
  expect(parseWorkbookDataValidationOperand(snapshot, "12:00:00", "time")).toEqual({kind: "literal", value: 0.5});
  expect(parseWorkbookDataValidationOperand(snapshot, "1,5", "textLength")).toBeNull();
  expect(parseWorkbookDataValidationOperand(snapshot, "-1", "textLength")).toBeNull();
  expect(parseWorkbookDataValidationOperand(snapshot, 1, "time")).toBeNull();
  expect(parseWorkbookDataValidationOperand(snapshot, "=SOMME(1,5;2)", "decimal")).toEqual({kind: "formula", formula: "=SUM(1.5,2)"});
  expect(parseWorkbookDataValidationOperand(snapshot, "=1+", "decimal")).toBeNull();
  expect(createWorkbookDataValidationDraftCommand(snapshot, {kind: "applyCustomFormulaRule", formula: "A1>0"})).toBeNull();
  expect(createWorkbookDataValidationDraftCommand(snapshot, {kind: "applyNumericRule", mode: "decimal", operator: "between", operand: "1"})).toBeNull();
  const command = createWorkbookDataValidationDraftCommand(snapshot, {kind: "applyNumericRule", mode: "decimal", operator: "between", operand: "1,5", operand2: "3,5"})!;
  expect((await session.execute(command)).status).toBe("committed");
  expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "2,5"}]})).status).toBe("committed");
  expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "5"}]})).status).toBe("rejected");
  session.dispose();
});
it("applies overlapping drafts in one history entry while preserving outside coverage", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10, formulaFunctionPacks: [aggregates]}, () => {});
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [range(0, 4)]});
  await session.execute(createWorkbookDataValidationDraftCommand(session.snapshot(), {kind: "applyCheckboxRule"})!);
  const before = session.snapshot().workbook.document();
  session.select("sheet-1", {activeCell: {row: 1, col: 0}, ranges: [range(1, 2)]});
  const draft = {kind: "applyListRule" as const, values: [" A ", "B", "A"]};
  const command = createWorkbookDataValidationDraftCommand(session.snapshot(), draft)!;
  draft.values[0] = "Changed";
  await session.createSheet("Other");
  expect((await session.execute(command)).status).toBe("committed");
  const rules = session.snapshot().workbook.sheet("sheet-1").dataValidationRules!;
  expect(rules).toHaveLength(2); expect(rules[0].ranges).toEqual([range(0), range(3, 4)]);
  expect(rules[1].condition).toMatchObject({source: {values: [" A ", "B"]}});
  await session.undo(); await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  session.dispose();
});
it("retains a moved list's source bindings when its displayed name is reapplied", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10, formulaFunctionPacks: [aggregates]}, () => {});
  await session.createSheet("Other");
  for (const [sheetId, input] of [["sheet-1", "Original"], ["sheet-2", "Wrong"]]) {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input}]});
    await session.execute({kind: "name.setRange", name: "Choices", sheetId, start: {row: 0, col: 1}, scope: {kind: "worksheet", sheetId}});
  }
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [range(0)]});
  await session.execute(createWorkbookDataValidationDraftCommand(session.snapshot(), {kind: "applyListRule", source: {kind: "namedRange", name: "Choices"}})!);
  await session.execute({kind: "range.move", sourceSheetId: "sheet-1", sourceRange: range(0), targetSheetId: "sheet-2", targetStart: {row: 5, col: 2}});
  session.select("sheet-2", {activeCell: {row: 5, col: 2}, ranges: [{start: {row: 5, col: 2}, end: {row: 5, col: 2}}]});
  const before = session.snapshot().workbook.document();
  await session.execute(createWorkbookDataValidationDraftCommand(session.snapshot(), {kind: "applyListRule", source: {kind: "namedRange", name: "Choices"}, inputMessage: {message: "Choose"}})!);
  expect(session.snapshot().workbook.dataValidation("sheet-2", {row: 5, col: 2})?.list).toEqual({values: ["Original"]});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  session.dispose();
});

it.each([
  ["31.12.2022", {kind: "literal", value: 44926}], ["1/2", null], ["2/2022", null],
  ["25:00", null], ["Feb-2", null],
] as const)("DV draft retains input grammar for %s", (input, expected) => {
  const session = createWorkbookSession({settings: {locale: "fr-FR", dateOrderPreference: "dmy", decimalSeparator: ",", thousandsSeparator: "."}}, () => {});
  try {
    expect(parseWorkbookDataValidationOperand(session.snapshot(), input, "date")).toEqual(expected);
    if (input === "25:00") expect(parseWorkbookDataValidationOperand(session.snapshot(), input, "time")).toBeNull();
  } finally {session.dispose();}
});

it('DUR-b Time mode enforces its range and parses the workbook decimal separator', async () => {
  const session = createWorkbookSession({settings: {locale: 'en-US', decimalSeparator: ','}}, error => {throw error;});
  try {
    const snapshot = session.snapshot();
    expect(parseWorkbookDataValidationOperand(snapshot, '30:00', 'time')).toBeNull();
    expect(parseWorkbookDataValidationOperand(snapshot, '1:75', 'time')).toEqual({kind: 'literal', value: 0.09375});
    // Time validation retains its pre-existing whole-second operand policy.
    expect(parseWorkbookDataValidationOperand(snapshot, '12:30,5', 'time')).toBeNull();
    expect(parseWorkbookDataValidationOperand(snapshot, '12:30,0', 'time')).toEqual({kind: 'literal', value: 750/86400});
    expect(parseWorkbookDataValidationOperand(snapshot, '12:30.0', 'time')).toBeNull();
    expect(parseWorkbookDataValidationOperand(snapshot, '12:30.5', 'time')).toBeNull();
    const command = createWorkbookDataValidationDraftCommand(snapshot, {kind: 'applyNumericRule', mode: 'time', operator: 'equal', operand: '1:75'});
    expect(command).not.toBeNull();
    expect((await session.execute(command!)).status).toBe('committed');
    const rules = session.snapshot().workbook.document().sheets['sheet-1'].dataValidationRules;
    expect(rules).toHaveLength(1);
    expect(rules![0].condition).toMatchObject({kind: 'number', mode: 'time', operand: {kind: 'literal', value: 0.09375}});
  } finally {session.dispose();}
});
