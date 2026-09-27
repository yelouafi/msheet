import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Find retirement contracts must not load the legacy engine");});
vi.mock("../SpreadsheetSession", () => {throw Error("Find retirement contracts must use the current session");});
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookSession, type WorkbookSession} from "../runtime";
const sheetId = "sheet-1", sessions: WorkbookSession[] = [];
async function setup(text: string) {
  const s = createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;}); sessions.push(s);
  await s.pasteText(text); s.selectCell(sheetId, {row: 0, col: 0}); return s;
}
afterEach(() => {for (const s of sessions.splice(0)) s.dispose();});
const cell = (s: WorkbookSession, col: number, id = sheetId) => s.snapshot().workbook.cell(id, {row: 0, col});
async function undoRedo(s: WorkbookSession, before: ReturnType<WorkbookSession["snapshot"]>) {
  const after = s.snapshot(); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
}
it("replaces the next formula reference, recalculates it and restores it through history", async () => {
  const s = await setup("1\t2\t=A1+1"); s.selectCell(sheetId, {row: 0, col: 1}); const before = s.snapshot();
  expect(await s.replaceNext({query: "A1", replacement: "B1"})).toMatchObject({ok: true, replacementCount: 1, match: {sheetId, address: "C1"}});
  expect(cell(s, 2)).toMatchObject({input: "=B1+1", value: {kind: "number", value: 3}});
  expect(s.snapshot().selection.activeCell).toEqual({row: 0, col: 2});
  await undoRedo(s, before); await s.undo(); expect(cell(s, 2)).toMatchObject({input: "=A1+1", value: {kind: "number", value: 2}});
});
it("replaces the selected match without skipping to a following occurrence", async () => {
  const s = await setup("old\told"), found = s.findNext({query: "old"});
  expect(found).toMatchObject({ok: true, match: {sheetId, address: "B1"}}); if (!found.ok) throw Error("Expected B1");
  const before = s.snapshot();
  expect(await s.replaceMatch(found.match, {query: "old", replacement: "new"})).toMatchObject({ok: true, replacementCount: 1, match: {address: "B1"}});
  expect([cell(s, 0)?.input, cell(s, 1)?.input]).toEqual(["old", "new"]);
  expect(s.snapshot().selection.activeCell).toEqual({row: 0, col: 1}); await undoRedo(s, before);
});
it("replaces every occurrence as one history entry while preserving unmatched input", async () => {
  const s = await setup("old old\told\tkeep"), before = s.snapshot();
  expect(await s.replaceAll({query: "old", replacement: "new"})).toEqual({ok: true, replacementCount: 3});
  expect([0, 1, 2].map(col => cell(s, col)?.input)).toEqual(["new new", "new", "keep"]); await undoRedo(s, before);
});
it("preserves whitespace-only replacements and removes exact-empty replacements", async () => {
  const s = await setup("old"), before = s.snapshot();
  expect(await s.replaceAll({query: "old", replacement: "   "})).toEqual({ok: true, replacementCount: 1});
  expect(cell(s, 0)).toMatchObject({input: "   ", value: "   ", source: {kind: "text"}}); await undoRedo(s, before); await s.undo();
  expect(await s.replaceAll({query: "old", replacement: ""})).toEqual({ok: true, replacementCount: 1});
  expect(cell(s, 0)).toBeUndefined(); await undoRedo(s, before);
});
it("replaces three matches across worksheets as one reversible commit", async () => {
  const s = await setup("old\told"); await s.createSheet("Other"); const other = s.snapshot().activeSheetId; await s.pasteText("old"); s.activateSheet(sheetId);
  const before = s.snapshot();
  expect(await s.replaceAll({query: "old", replacement: "new", within: "workbook"})).toEqual({ok: true, replacementCount: 3});
  expect([cell(s, 0)?.input, cell(s, 1)?.input, cell(s, 0, other)?.input]).toEqual(["new", "new", "new"]); await undoRedo(s, before);
});
it("honors case-sensitive and insensitive whole-cell replacement", async () => {
  const s = await setup("old\tOld\tolder"), before = s.snapshot();
  expect(await s.replaceAll({query: "old", replacement: "new", matchCase: true, matchEntireCell: true})).toEqual({ok: true, replacementCount: 1});
  expect([0, 1, 2].map(col => cell(s, col)?.input)).toEqual(["new", "Old", "older"]); await undoRedo(s, before); await s.undo();
  expect(await s.replaceAll({query: "old", replacement: "new", matchCase: false, matchEntireCell: true})).toEqual({ok: true, replacementCount: 2});
  expect([0, 1, 2].map(col => cell(s, col)?.input)).toEqual(["new", "new", "older"]); await undoRedo(s, before);
});
it("counts a wildcard whole-cell replacement once", async () => {
  const s = await setup("abc"), before = s.snapshot();
  expect(await s.replaceAll({query: "*", replacement: "x"})).toEqual({ok: true, replacementCount: 1}); expect(cell(s, 0)?.input).toBe("x"); await undoRedo(s, before);
});
it("finds displayed values only on request and never replaces a formula's computed value", async () => {
  const s = await setup("2\t3\t=SUM(A1:B1)"), before = s.snapshot();
  expect(s.findAll({query: "SUM"})).toMatchObject({ok: true, matches: [{sheetId, address: "C1", text: "=SUM(A1:B1)"}]});
  expect(s.findAll({query: "5", lookIn: "values"})).toMatchObject({ok: true, matches: [{sheetId, address: "C1", text: "5"}]});
  expect(s.findAll({query: "SUM", lookIn: "values"})).toEqual({ok: true, matches: []});
  expect(await s.replaceAll({query: "5", replacement: "6"})).toEqual({ok: false, code: "noMatch"});
  expect(s.snapshot()).toBe(before); expect(cell(s, 2)).toMatchObject({input: "=SUM(A1:B1)", value: {kind: "number", value: 5}});
});
it("rejects replacement and values-only paste without partial writes or history", async () => {
  const s = await setup("old");
  for (const [col, value] of [[0, "old"], [1, "allowed"]] as const)
    await s.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 0, col}, end: {row: 0, col}}],
      condition: {kind: "list", source: {kind: "literal", values: [value]}}, allowBlank: true, invalidBehavior: "reject"}});
  const before = s.snapshot();
  expect(await s.replaceAll({query: "old", replacement: "new"})).toMatchObject({ok: false, code: "dataValidation"});
  expect(s.snapshot().validationFeedback).toMatchObject({kind: "error", issue: {sheetId, row: 0, col: 0, constraint: "list"}});
  expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().history).toBe(before.history);
  s.copySelection(); s.selectCell(sheetId, {row: 0, col: 1});
  expect(await s.pasteSpecial({mode: "values", operation: "none", transpose: false, skipBlanks: false})).toMatchObject({status: "rejected", code: "dataValidation"});
  expect(s.snapshot().validationFeedback).toMatchObject({kind: "error", issue: {sheetId, row: 0, col: 1, constraint: "list"}});
  expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().history).toBe(before.history);
});
