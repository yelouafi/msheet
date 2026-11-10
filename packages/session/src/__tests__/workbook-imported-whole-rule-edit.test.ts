import {expect, it} from "vitest";
import {parseRuntimeXlsxWorkbook} from "@msheet/workbook-xlsx/runtime";
import {loadWorkbookSession} from "../workbook-session";
import {createWorkbookConditionalFormatEditor} from "../workbook-conditional-format-editor";
import {createWorkbookDataValidationEditor} from "../workbook-data-validation-editor";

it.each([undefined, 200000])("X11 CF manager retains whole coverage and DV dialog edits D1 with an edge tail (reads=%s)", async maxCellReads => {
  const module = "node:fs/promises", {readFile} = await import(module);
  const input = new Uint8Array(await readFile(new URL("../../../workbook-xlsx/test-data/whole-rule-ranges/s4r3save.xlsx", import.meta.url)));
  const imported = await parseRuntimeXlsxWorkbook(input, {calculationLimits: {maxCellReads}});
  const loaded = loadWorkbookSession(imported.document, {calculationLimits: {maxCellReads}}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  const session = loaded.session, editor = createWorkbookConditionalFormatEditor(session), sheetId = "sheet-1";
  try {
    const before = session.snapshot(), model = editor.read()!;
    expect(model.rules).toHaveLength(3);
    const row = model.rules[0], rule = row.rule;
    expect(row.rangeText).toBe("C1:C1048576");
    if (rule.condition.type !== "formula") throw Error("Expected imported formula condition");
    // The panel hydrates this exact text. Known coverage must survive that
    // unchanged draft even though general whole-range parsing is deferred.
    expect(editor.parseRangeText(row.rangeText)).toEqual([{start: {row: 0, col: 2}, end: {row: 1048575, col: 2}}]);
    expect(await editor.dispatchRuleCommand({kind: "updateConditionalFormatRule", ruleId: rule.id,
      condition: rule.condition, format: {bold: true}, stopIfTrue: false})).toBe(true);
    const afterCF = session.snapshot().workbook.document().sheets[sheetId].conditionalFormats!;
    expect(afterCF).toHaveLength(3); expect(afterCF[0]).toMatchObject({ranges: [{start: {row: 0, col: 2}, end: {row: 1048575, col: 2}}], format: {bold: true}}); expect(afterCF[0].stopIfTrue).toBeUndefined();
    const dv = before.workbook.sheet(sheetId).dataValidationRules!;
    expect(dv).toHaveLength(1);
    session.select(sheetId, {activeCell: {row: 0, col: 3}, ranges: [{start: {row: 0, col: 3}, end: {row: 0, col: 3}}]});
    const dialog = createWorkbookDataValidationEditor(session);
    try {
      expect(dialog.read()).toMatchObject({selectionRangeText: "D1", numericOperandText: "1", numericOperand2Text: "9", targetLost: false});
      expect(await dialog.dispatchCommand({kind: "applyNumericRule", mode: "wholeNumber", operator: "between", operand: "1", operand2: "9",
        allowBlank: dv[0].allowBlank, invalidBehavior: dv[0].invalidBehavior,
        errorMessage: {title: "Whole numbers", message: "Use 1 to 9"}})).toEqual({ok: true, changed: true});
    } finally {dialog.dispose();}
    const afterDV = session.snapshot().workbook.document().sheets[sheetId].dataValidationRules!;
    const condition = {kind: "number", mode: "wholeNumber", operator: "between", operand: {kind: "literal", value: 1}, operand2: {kind: "literal", value: 9}};
    expect(afterDV).toHaveLength(2);
    expect(afterDV[0]).toMatchObject({ranges: [{start: {row: 1, col: 3}, end: {row: 1048575, col: 3}}], condition});
    expect(afterDV[0].errorMessage).toBeUndefined();
    expect(afterDV[1]).toMatchObject({ranges: [{start: {row: 0, col: 3}, end: {row: 0, col: 3}}], condition,
      errorMessage: {title: "Whole numbers", message: "Use 1 to 9"}});
    expect(session.snapshot().workbook.dataValidation(sheetId, {row: 0, col: 3})?.rule.errorMessage).toEqual({title: "Whole numbers", message: "Use 1 to 9"});
    expect([session.snapshot().workbook.sheet(sheetId).rows, session.snapshot().workbook.sheet(sheetId).columns]).toEqual([100, 26]);
    expect(before.workbook.document()).toEqual(imported.document);
  } finally {editor.dispose(); session.dispose();}
});
