import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must not load the legacy workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, createWorkbookConditionalFormatEditor, type ConditionalFormatRuleCommand} from "../runtime";
it("dismisses the submitted copy outline for conditional-format commands while retaining paste data", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;});
  const editor = createWorkbookConditionalFormatEditor(session);
  try {
    await session.pasteText("12");
    const run = async (command: ConditionalFormatRuleCommand) => {
      session.copySelection(); const before = session.snapshot();
      expect(before.clipboardOverlayVisible).toBe(true);
      expect(await editor.dispatchRuleCommand(command)).toBe(true);
      expect(session.snapshot().clipboardOverlayVisible).toBe(false);
      expect(session.snapshot().clipboard).toBe(before.clipboard);
    };
    await run({kind: "addGreaterThanConditionalFormatRule", value: 10, format: {bgColor: "#fce8e6"}});
    const ruleId = editor.readPanel()!.allRules[0].id;
    await run({kind: "updateGreaterThanConditionalFormatRule", ruleId, value: 20, format: {textColor: "#0b8043"}});
    await run({kind: "duplicateConditionalFormatRule", ruleId});
    expect(editor.readPanel()!.allRules).toHaveLength(2);
    expect(editor.readPanel()!.allRules[0].id).toBe(ruleId);
    await run({kind: "moveConditionalFormatRule", ruleId, direction: "down"});
    await run({kind: "clearAllConditionalFormatRules"});
    expect(editor.readPanel()!.allRules).toHaveLength(0);
  } finally {editor.dispose(); session.dispose();}
});
it("adds, updates, duplicates and deletes rules with exact undo and redo", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;});
  const editor = createWorkbookConditionalFormatEditor(session);
  try {
    session.goTo("A1:A2");
    const run = async (command: ConditionalFormatRuleCommand) => {
      const before = session.snapshot().workbook.document();
      expect(await editor.dispatchRuleCommand(command)).toBe(true);
      const after = session.snapshot().workbook.document();
      await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
      await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
    };
    await run({kind: "addGreaterThanConditionalFormatRule", value: 5, format: {bgColor: "#fce8e6"}});
    const firstRule = editor.readPanel()!.allRules[0];
    expect(firstRule).toMatchObject({ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}], condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {bgColor: "#fce8e6"}});
    expect(firstRule.id).toBeTruthy();
    await run({kind: "updateGreaterThanConditionalFormatRule", ruleId: firstRule.id, value: 10, format: {textColor: "#0b8043"}, ranges: [{start: {row: 2, col: 0}, end: {row: 3, col: 0}}]});
    expect(editor.readPanel()!.allRules[0]).toMatchObject({ranges: [{start: {row: 2, col: 0}, end: {row: 3, col: 0}}], condition: {type: "cellValue", operator: "greaterThan", value: 10}, format: {textColor: "#0b8043"}});
    await run({kind: "duplicateConditionalFormatRule", ruleId: firstRule.id});
    expect(editor.readPanel()!.allRules).toHaveLength(2);
    await run({kind: "deleteConditionalFormatRule", ruleId: firstRule.id});
    expect(editor.readPanel()!.allRules).toHaveLength(1);
  } finally {editor.dispose(); session.dispose();}
});
it("preserves a new copy made by a rule-commit subscriber", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;});
  const editor = createWorkbookConditionalFormatEditor(session);
  try {
    await session.pasteText("12"); session.copySelection();
    const original = session.snapshot().clipboard; let copied = false;
    const unsubscribe = session.subscribe(() => {
      if (!copied && editor.readPanel()!.allRules.length > 0) {copied = true; session.copySelection();}
    });
    try {
      expect(await editor.dispatchRuleCommand({kind: "addGreaterThanConditionalFormatRule", value: 10, format: {bold: true}})).toBe(true);
      expect(copied).toBe(true); expect(session.snapshot().clipboard).not.toBe(original);
      expect(session.snapshot().clipboardOverlayVisible).toBe(true);
    } finally {unsubscribe();}
  } finally {editor.dispose(); session.dispose();}
});
it("preserves the outline and document when a rule command cannot change anything", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;});
  const editor = createWorkbookConditionalFormatEditor(session);
  try {
    await session.pasteText("12"); session.copySelection(); const before = session.snapshot();
    expect(await editor.dispatchRuleCommand({kind: "deleteConditionalFormatRule", ruleId: "missing"})).toBe(false);
    expect(session.snapshot()).toBe(before);
    expect(await editor.dispatchRuleCommand({kind: "clearAllConditionalFormatRules"})).toBe(true);
    expect(session.snapshot().clipboardOverlayVisible).toBe(true);
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toBe(before.history);
  } finally {editor.dispose(); session.dispose();}
});
