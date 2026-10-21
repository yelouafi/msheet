import {presentCellFormat} from "@msheet/core/cell-format";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, createWorkbookConditionalFormatEditor, type ConditionalFormatRuleCommand} from "../runtime";
const cleanup: (() => void)[] = [];
afterEach(() => {for (const dispose of cleanup.splice(0)) dispose();});
async function fixture(text = "9") {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  const editor = createWorkbookConditionalFormatEditor(session);
  cleanup.push(() => {editor.dispose(); session.dispose();});
  await session.pasteText(text); session.goTo("A1");
  return {session, editor, rules: () => editor.readPanel()!.allRules,
    color: (row = 0, col = 0) => presentCellFormat(session.snapshot().workbook.format("sheet-1", {row, col}).format)?.bgColor,
    run: async (command: ConditionalFormatRuleCommand) => {expect(await editor.dispatchRuleCommand(command)).toBe(true);}};
}
it("updates, deletes and reorders rule precedence with history", async () => {
  const {session, rules, color, run} = await fixture();
  await run({kind: "addGreaterThanConditionalFormatRule", value: 5, format: {bgColor: "#fce8e6"}}); const first = rules()[0].id;
  await run({kind: "addGreaterThanConditionalFormatRule", value: 3, format: {bgColor: "#d7f4df"}}); const second = rules()[0].id;
  expect(color()).toBe("#d7f4df");
  await run({kind: "moveConditionalFormatRule", ruleId: second, direction: "down"});
  expect(rules().map(rule => rule.id)).toEqual([first, second]); expect(color()).toBe("#fce8e6");
  const before = session.snapshot().workbook.document();
  await run({kind: "updateGreaterThanConditionalFormatRule", ruleId: first, value: 10, format: {bgColor: "#fff4cc"}});
  const after = session.snapshot().workbook.document(); expect(color()).toBe("#d7f4df");
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); expect(color()).toBe("#fce8e6");
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after); expect(color()).toBe("#d7f4df");
  await run({kind: "deleteConditionalFormatRule", ruleId: second});
  expect(rules().map(rule => rule.id)).toEqual([first]); expect(color()).toBeUndefined();
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(after);
  expect(rules().map(rule => rule.id)).toEqual([first, second]); expect(color()).toBe("#d7f4df");
});
it("duplicates immediately below its source with matching condition, format, ranges and stop-if-true", async () => {
  const {session, rules, run} = await fixture();
  await run({kind: "addGreaterThanConditionalFormatRule", value: 5, format: {bgColor: "#fce8e6", italic: true}, stopIfTrue: true});
  const source = rules()[0], before = session.snapshot().workbook.document();
  await run({kind: "duplicateConditionalFormatRule", ruleId: source.id});
  expect(rules()).toHaveLength(2); expect(rules()[0]).toEqual(source); expect(rules()[1].id).not.toBe(source.id);
  expect(rules()[1]).toMatchObject({condition: source.condition, format: source.format, ranges: source.ranges, stopIfTrue: true});
  const after = session.snapshot().workbook.document();
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); expect(rules()).toHaveLength(1);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after); expect(rules()).toHaveLength(2);
});
it("clears selected rules with effective-format and exact-history restoration", async () => {
  const {session, rules, color, run} = await fixture();
  await run({kind: "addGreaterThanConditionalFormatRule", value: 5, format: {bgColor: "#fce8e6"}});
  const before = session.snapshot().workbook.document(); expect(color()).toBe("#fce8e6");
  await run({kind: "clearSelectedConditionalFormatRules"}); expect(rules()).toEqual([]); expect(color()).toBeUndefined();
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); expect(rules()).toHaveLength(1); expect(color()).toBe("#fce8e6");
});
it("trims around a partially cleared selection without clearing neighboring cells", async () => {
  const {session, rules, color, run} = await fixture("9\t9\t9\n9\t9\t9\n9\t9\t9");
  await run({kind: "addGreaterThanConditionalFormatRule", value: 5, format: {bgColor: "#fce8e6"}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
  session.goTo("B2"); await run({kind: "clearSelectedConditionalFormatRules"});
  expect(rules()[0].ranges).toEqual([
    {start: {row: 0, col: 0}, end: {row: 0, col: 2}}, {start: {row: 2, col: 0}, end: {row: 2, col: 2}},
    {start: {row: 1, col: 0}, end: {row: 1, col: 0}}, {start: {row: 1, col: 2}, end: {row: 1, col: 2}},
  ]);
  expect(color(0, 0)).toBe("#fce8e6"); expect(color(1, 1)).toBeUndefined(); expect(color(2, 2)).toBe("#fce8e6");
});
it("clears only overlapping areas of a multi-range rule", async () => {
  const {session, rules, color, run} = await fixture("9\t\t9\n9\t\t9");
  await run({kind: "addGreaterThanConditionalFormatRule", value: 5, format: {bgColor: "#fce8e6"}, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}, {start: {row: 0, col: 2}, end: {row: 1, col: 2}}]});
  session.goTo("A1:A2"); await run({kind: "clearSelectedConditionalFormatRules"});
  expect(rules()[0].ranges).toEqual([{start: {row: 0, col: 2}, end: {row: 1, col: 2}}]);
  expect(color(0, 0)).toBeUndefined(); expect(color(0, 2)).toBe("#fce8e6");
});
it("clears all active-sheet rules and restores them together", async () => {
  const {session, rules, color, run} = await fixture();
  await run({kind: "addGreaterThanConditionalFormatRule", value: 5, format: {bgColor: "#fce8e6"}});
  await run({kind: "addGreaterThanConditionalFormatRule", value: 3, format: {textColor: "#0b8043"}});
  const before = session.snapshot().workbook.document();
  await run({kind: "clearAllConditionalFormatRules"}); expect(rules()).toEqual([]); expect(color()).toBeUndefined();
  expect(presentCellFormat(session.snapshot().workbook.format("sheet-1", {row: 0, col: 0}).format)?.textColor).toBe("#000000");
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); expect(rules()).toHaveLength(2);
});
