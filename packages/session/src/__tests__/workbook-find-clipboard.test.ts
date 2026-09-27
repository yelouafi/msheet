import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Find clipboard contracts must not load the legacy engine");});
vi.mock("../SpreadsheetSession", () => {throw Error("Find clipboard contracts must use the current session");});
import {createWorkbookSession, executeWorkbookFindCommand, type WorkbookSession, type WorkbookFindCommand} from "../runtime";
const sheetId = "sheet-1", sessions: WorkbookSession[] = [];
async function setup() {
  const s = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;}); sessions.push(s);
  await s.pasteText("old\nold"); s.selectCell(sheetId, {row: 0, col: 0}); s.copySelection(); return s;
}
afterEach(() => {for (const s of sessions.splice(0)) s.dispose();});
it.each(["findNext", "selectFindMatch", "replaceNext", "replaceMatch", "replaceAll"] as const)("dismisses the submitted outline after successful %s without discarding paste data", async kind => {
  const s = await setup(), clipboard = s.snapshot().clipboard, before = s.snapshot();
  const all = s.findAll({query: "old"}); if (!all.ok) throw Error("Expected matches");
  const command: WorkbookFindCommand = kind === "selectFindMatch" ? {kind, match: all.matches[0]}
    : kind === "replaceMatch" ? {kind, match: all.matches[0], options: {query: "old", replacement: "new"}}
    : kind === "findNext" ? {kind, options: {query: "old"}}
    : {kind, options: {query: "old", replacement: "new"}};
  const result = await executeWorkbookFindCommand(s, command);
  expect(typeof result === "boolean" ? result : result.ok).toBe(true);
  expect(s.snapshot().clipboardOverlayVisible).toBe(false); expect(s.snapshot().clipboard).toBe(clipboard);
  if (kind === "findNext") expect(s.snapshot().selection.activeCell).toEqual({row: 1, col: 0});
  if (kind === "selectFindMatch") expect(s.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
  if (kind === "replaceAll") {
    expect(result).toEqual({ok: true, replacementCount: 2});
    for (const row of [0, 1]) expect(s.snapshot().workbook.cell(sheetId, {row, col: 0})?.input).toBe("new");
    expect(s.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  }
});
it("preserves the outline for Find All and rejected navigation or replacement", async () => {
  const s = await setup(), before = s.snapshot();
  expect(await executeWorkbookFindCommand(s, {kind: "findAll", options: {query: "old"}})).toMatchObject({ok: true, matches: [{row: 0}, {row: 1}]});
  expect(s.snapshot()).toBe(before);
  expect(await executeWorkbookFindCommand(s, {kind: "findNext", options: {query: "missing"}})).toEqual({ok: false, code: "noMatch"});
  expect(s.snapshot()).toBe(before);
  expect(await executeWorkbookFindCommand(s, {kind: "replaceAll", options: {query: "", replacement: "new"}})).toEqual({ok: false, code: "empty"});
  expect(s.snapshot()).toBe(before);
  const all = s.findAll({query: "old"}); if (!all.ok) throw Error("Expected matches");
  expect(await executeWorkbookFindCommand(s, {kind: "selectFindMatch", match: {...all.matches[0], sheetId: "missing"}})).toBe(false);
  expect(s.snapshot()).toBe(before);
});
it("preserves a newer copy while replacement is queued", async () => {
  const s = await setup();
  const pending = executeWorkbookFindCommand(s, {kind: "replaceAll", options: {query: "old", replacement: "new"}});
  s.copySelection(); const clipboard = s.snapshot().clipboard;
  expect(await pending).toEqual({ok: true, replacementCount: 2});
  expect(s.snapshot().clipboardOverlayVisible).toBe(true); expect(s.snapshot().clipboard).toBe(clipboard);
});
it("preserves a newer copy created by a Find navigation subscriber", async () => {
  const s = await setup(); let copied = false;
  s.subscribe(() => {if (!copied && s.snapshot().selection.activeCell.row === 1) {copied = true; s.copySelection();}});
  expect(await executeWorkbookFindCommand(s, {kind: "findNext", options: {query: "old"}})).toMatchObject({ok: true, match: {row: 1}});
  expect(copied).toBe(true); expect(s.snapshot().clipboardOverlayVisible).toBe(true);
});

it("keeps the submitted dismissal behavior when a caller mutates its queued descriptor", async () => {
  const s = await setup(), command = {kind: "replaceAll" as const, options: {query: "old", replacement: "new"}};
  const pending = executeWorkbookFindCommand(s, command);
  (command as {kind: string}).kind = "findAll";
  expect(await pending).toEqual({ok: true, replacementCount: 2});
  expect(s.snapshot().clipboardOverlayVisible).toBe(false);
});
