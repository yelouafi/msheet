import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {createWorkbookConditionalFormatEditor} from "../workbook-conditional-format-editor";
it("retains rule ownership while formula picking visits another worksheet", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), editor = createWorkbookConditionalFormatEditor(session);
  await session.createSheet("Other Sheet");
  expect(editor.getActiveSheetId()).toBe("sheet-2");
  expect(editor.read()?.sheetId).toBe("sheet-1");
  expect(editor.formatFormulaReferenceRanges([{start: {row: 0, col: 0}, end: {row: 1, col: 1}}], "sheet-2")).toBe("'Other Sheet'!A1:B2");
  expect(editor.formatFormulaReferenceRanges([{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], "sheet-2", ",", "sheet-2")).toBe("'Other Sheet'!A1");
  expect(await editor.dispatchRuleCommand({kind: "addConditionalFormatRule",
    condition: {type: "formula", formula: "='Other Sheet'!A1>2"}, format: {bold: true}})).toBe(true);
  expect(session.snapshot().workbook.sheet("sheet-1").conditionalFormats).toHaveLength(1);
  expect(session.snapshot().workbook.sheet("sheet-2").conditionalFormats ?? []).toHaveLength(0);
  editor.dispatchReferenceHighlightCommand({kind: "setReferenceHighlightSource", source: {kind: "conditionalFormat", target: "formulaInput", input: "='Other Sheet'!A1"}});
  expect(session.snapshot().conditionalFormatReference?.sheetId).toBe("sheet-1");
  editor.dispose(); expect(session.snapshot().conditionalFormatReference).toBeNull();
  expect(() => editor.read()).toThrow();
  session.dispose();
});
it("closes semantic access to removed owners and safely releases an already disposed session", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), editor = createWorkbookConditionalFormatEditor(session);
  await session.createSheet("Other");
  await session.execute({kind: "sheet.delete", sheetId: "sheet-1"});
  expect(editor.read()).toBeNull();
  expect(await editor.dispatchRuleCommand({kind: "clearAllConditionalFormatRules"})).toBe(false);
  session.dispose(); expect(() => editor.dispose()).not.toThrow();
});
