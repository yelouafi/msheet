import {presentCellFormat} from "@msheet/core/cell-format";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, createWorkbookConditionalFormatEditor} from "../runtime";
const cleanup: (() => void)[] = [];
afterEach(() => {for (const dispose of cleanup.splice(0)) dispose();});
async function fixture() {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  const editor = createWorkbookConditionalFormatEditor(session);
  cleanup.push(() => {editor.dispose(); session.dispose();});
  await session.pasteText("9\t9"); session.goTo("A1");
  return {session, editor, format: (col = 0) => presentCellFormat(session.snapshot().workbook.format("sheet-1", {row: 0, col}).format)};
}
it("stops later matching rules until stop-if-true is explicitly disabled", async () => {
  const {session, editor, format} = await fixture();
  const ranges = [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}];
  await editor.dispatchRuleCommand({kind: "addGreaterThanConditionalFormatRule", value: 5, format: {textColor: "#0b8043"}, ranges});
  await editor.dispatchRuleCommand({kind: "addGreaterThanConditionalFormatRule", value: 5, format: {bgColor: "#fce8e6"}, ranges, stopIfTrue: true});
  const top = editor.readPanel()!.allRules[0]; expect(top.stopIfTrue).toBe(true);
  expect(format()?.bgColor).toBe("#fce8e6"); expect(format()?.textColor).toBe("#000000");
  const before = session.snapshot().workbook.document();
  expect(await editor.dispatchRuleCommand({kind: "updateGreaterThanConditionalFormatRule", ruleId: top.id, value: 5, format: {bgColor: "#fce8e6"}, ranges, stopIfTrue: false})).toBe(true);
  expect(editor.readPanel()!.allRules[0].stopIfTrue).toBeUndefined();
  expect(format()).toMatchObject({bgColor: "#fce8e6", textColor: "#0b8043"});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
});
it("adds and updates explicit apply ranges independently of the selection", async () => {
  const {session, editor, format} = await fixture();
  await editor.dispatchRuleCommand({kind: "addGreaterThanConditionalFormatRule", value: 5, format: {bgColor: "#fce8e6"}, ranges: [{start: {row: 0, col: 1}, end: {row: 0, col: 1}}]});
  const id = editor.readPanel()!.allRules[0].id;
  expect(format()?.bgColor).toBeUndefined(); expect(format(1)?.bgColor).toBe("#fce8e6");
  const before = session.snapshot().workbook.document(), ranges = [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}];
  await editor.dispatchRuleCommand({kind: "updateGreaterThanConditionalFormatRule", ruleId: id, value: 5, format: {bgColor: "#d7f4df"}, ranges});
  expect(format()?.bgColor).toBe("#d7f4df"); expect(format(1)?.bgColor).toBeUndefined();
  expect(editor.readPanel()!.allRules[0].ranges).toEqual(ranges);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  expect(format()?.bgColor).toBeUndefined(); expect(format(1)?.bgColor).toBe("#fce8e6");
});
it("retains existing ranges and stop-if-true when an update omits them", async () => {
  const {session, editor, format} = await fixture();
  await editor.dispatchRuleCommand({kind: "addGreaterThanConditionalFormatRule", value: 5, format: {bold: true}, stopIfTrue: true});
  const source = editor.readPanel()!.allRules[0]; session.goTo("B1");
  const before = session.snapshot().workbook.document();
  await editor.dispatchRuleCommand({kind: "updateGreaterThanConditionalFormatRule", ruleId: source.id, value: 7, format: {italic: true}});
  expect(editor.readPanel()!.allRules[0]).toMatchObject({ranges: source.ranges, stopIfTrue: true});
  expect(format()?.italic).toBe(true); expect(format(1)?.italic).toBeUndefined();
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
});
it.each(["unsupported alignment", "outside grid"] as const)("rejects %s without modifying workbook, history or clipboard", async kind => {
  const {session, editor} = await fixture(); session.copySelection(); const before = session.snapshot();
  await expect(editor.dispatchRuleCommand({kind: "addGreaterThanConditionalFormatRule", value: 5, format: kind === "unsupported alignment" ? {align: "centerAcrossSelection"} : {bold: true},
    ranges: kind === "outside grid" ? [{start: {row: -1, col: 0}, end: {row: 0, col: 0}}] : undefined})).rejects.toThrow();
  const after = session.snapshot(); expect(after.workbook).toBe(before.workbook); expect(after.history).toBe(before.history);
  expect(after.clipboard).toBe(before.clipboard); expect(after.clipboardOverlayVisible).toBe(true);
});
