import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {createWorkbookDataValidationEditor} from "../workbook-data-validation-editor";
import {getWorkbookReferencePickReadModel} from "../workbook-reference-pick";
it("keeps a dialog's target while picking another worksheet and clearing after navigation", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const editor = createWorkbookDataValidationEditor(session);
  session.beginReferencePick({targetId: "dv-formula", mode: "formula", allowMultiple: true, sheetPolicy: "any", ownerSheetId: editor.sheetId,
    input: {value: "", selectionStart: 0, selectionEnd: 0}});
  await session.createSheet("Other Sheet");
  expect(editor.read()?.activeSheetId).toBe("sheet-2");
  expect(getWorkbookReferencePickReadModel(session.snapshot())?.projection?.value).toBe("='Other Sheet'!A1");
  expect(session.commitReferencePick()).toMatchObject({status: "committed", sheetId: "sheet-2", reference: "'Other Sheet'!A1"});
  expect(session.snapshot().activeSheetId).toBe("sheet-1");
  expect(await editor.dispatchCommand({kind: "applyCustomFormulaRule", formula: "='Other Sheet'!A1>0"})).toEqual({ok: true, changed: true});
  expect(session.snapshot().workbook.sheet("sheet-1").dataValidationRules).toHaveLength(1);
  expect(session.snapshot().workbook.sheet("sheet-2").dataValidationRules).toHaveLength(0);
  expect(editor.parseRangeText("sheet-2", "A11")).toEqual({start: {row: 10, col: 0}, end: {row: 10, col: 0}});
  expect(editor.parseRangeText("missing", "A1")).toBeNull();
  expect(await editor.dispatchCommand({kind: "clearSelectedRules"})).toEqual({ok: true, changed: true});
  expect(session.snapshot().workbook.sheet("sheet-1").dataValidationRules).toHaveLength(0);
  await session.undo();
  await session.execute({kind: "sheet.delete", sheetId: "sheet-1"});
  expect(editor.read()).toMatchObject({targetLost: true, selectionRangeText: "#REF!", targetSheetId: "sheet-1"});
  expect(await editor.dispatchCommand({kind: "applyCheckboxRule"})).toEqual({ok: false, code: "targetLost"});
  session.dispose();
});
it("localizes authored operands and exposes scoped names and source errors", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr"}});
  const editor = createWorkbookDataValidationEditor(session);
  await editor.dispatchCommand({kind: "applyNumericRule", mode: "decimal", operator: "between", operand: "1,5", operand2: "=SOMME(1,5;2)"});
  expect(editor.read()).toMatchObject({numericOperandText: "1,5", numericOperand2Text: "=SOMME(1,5;2)"});
  await session.execute({kind: "name.setRange", name: "Choices", sheetId: "sheet-1", start: {row: 0, col: 1}});
  expect(editor.read()?.namedRangeNames).toEqual(["Choices"]);
  await editor.dispatchCommand({kind: "applyListRule", source: {kind: "namedRange", name: "Missing"}});
  expect(editor.read()?.sourceError?.code).toBe("missingNamedRange");
  session.dispose();
});
