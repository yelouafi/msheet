import {presentCellFormat} from "@msheet/core/cell-format";
import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {createWorkbookConditionalFormatEditor} from "../workbook-conditional-format-editor";
it("retains rule ownership while formula picking visits another worksheet", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), editor = createWorkbookConditionalFormatEditor(session);
  await session.createSheet("Other Sheet");
  expect(editor.getActiveSheetId()).toBe("sheet-2");
  expect(editor.read()?.sheetId).toBe("sheet-1");
  expect(await editor.dispatchRuleCommand({kind: "addConditionalFormatRule",
    condition: {type: "formula", formula: "='Other Sheet'!A1>2"}, format: {bold: true}})).toBe(true);
  expect(session.snapshot().workbook.sheet("sheet-1").conditionalFormats).toHaveLength(1);
  expect(session.snapshot().workbook.sheet("sheet-2").conditionalFormats ?? []).toHaveLength(0);
  editor.setReferenceHighlight({target: "formulaInput", input: "='Other Sheet'!A1"});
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

it("authors new rules at highest priority and exposes only panel-relevant selection changes", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), editor = createWorkbookConditionalFormatEditor(session);
  await session.pasteText("9");
  await editor.dispatchRuleCommand({kind: "addConditionalFormatRule", condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {bgColor: "#0000ff"}});
  const before = session.snapshot().workbook.document();
  await editor.dispatchRuleCommand({kind: "addConditionalFormatRule", condition: {type: "cellValue", operator: "greaterThan", value: 3}, format: {bgColor: "#ff0000"}, stopIfTrue: true});
  const after = session.snapshot().workbook.document(), panel = editor.readPanel();
  expect(panel?.allRules.map(rule => rule.id)).toEqual(["rule-2", "rule-1"]);
  expect(presentCellFormat(session.snapshot().workbook.format("sheet-1", {row: 0, col: 0}).format)?.bgColor).toBe("#ff0000");
  session.goTo("B1"); expect(editor.readPanel()).toEqual(panel);
  expect(editor.read()?.selectionRangeText).toBe("B1");
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  editor.dispose(); session.dispose();
});

it("works from the selection captured before a reference pick while the pick moves the selection", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), editor = createWorkbookConditionalFormatEditor(session);
  await session.pasteText("9\t9");
  await editor.dispatchRuleCommand({kind: "addConditionalFormatRule", condition: {type: "cellValue", operator: "greaterThan", value: 5},
    format: {bold: true}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]});
  session.goTo("A1");
  const seen: string[] = [];
  const unsubscribe = editor.subscribeSelectionRanges((ranges, sheetId) => seen.push(`${sheetId}:${ranges.length}:${ranges[0]?.start.col}`));
  expect(session.beginReferencePick({targetId: "applyRange", mode: "range", allowMultiple: true, sheetPolicy: "owner", ownerSheetId: "sheet-1"})).toBe(true);
  session.goTo("C3:D4");
  expect(editor.getActiveSheetId()).toBe("sheet-1");
  expect(editor.getCurrentSelectionRanges()).toEqual([{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]);
  expect(editor.getCurrentSelectionRangeText()).toBe("A1");
  expect(editor.getRulesMenuAvailability()).toEqual({clearAll: true, clearSelected: true});
  expect(seen).toEqual([]);
  expect(session.commitReferencePick()).toMatchObject({status: "committed", value: "C3:D4"});
  expect(editor.getCurrentSelectionRangeText()).toBe("A1");
  expect(seen).toEqual([]);
  session.goTo("B1");
  expect(seen).toEqual(["sheet-1:1:1"]);
  expect(editor.getRulesMenuAvailability()).toEqual({clearAll: true, clearSelected: false});
  unsubscribe(); editor.dispose(); session.dispose();
});

it("names its owner sheet for the panel's target line while another sheet is active", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), editor = createWorkbookConditionalFormatEditor(session);
  expect(editor.readPanel()?.sheetName).toBe("Sheet1");
  await session.execute({kind: "sheet.rename", sheetId: "sheet-1", name: "Budget"});
  await session.createSheet("Other");
  expect(session.snapshot().activeSheetId).toBe("sheet-2");
  expect(editor.readPanel()?.sheetName).toBe("Budget");
  editor.dispose(); session.dispose();
});
