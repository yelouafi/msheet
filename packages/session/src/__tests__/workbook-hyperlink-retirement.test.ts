import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Hyperlink contracts must not load the legacy engine");});
vi.mock("../SpreadsheetSession", () => {throw Error("Hyperlink contracts must use the current session");});
import {createWorkbookSession, getWorkbookHyperlinkReadModel as model, getWorkbookHyperlinkDestination as destination,
  type HyperlinkAuthoringDraft, type WorkbookSession} from "../runtime";
const sheetId = "sheet-1", cell = {row: 0, col: 0}, sessions: WorkbookSession[] = [];
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
function setup() {const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;}); sessions.push(s); return s;}
afterEach(() => {for (const s of sessions.splice(0)) s.dispose();});
const read = (s: WorkbookSession, draft: Partial<HyperlinkAuthoringDraft> = {}) => model(s.snapshot(), {...model(s.snapshot()).draft, ...draft});
async function author(s: WorkbookSession, draft: Partial<HyperlinkAuthoringDraft>) {
  const command = read(s, draft).command; expect(command).not.toBeNull();
  expect((await s.execute(command!)).status).toBe("committed");
}
const link = (s: WorkbookSession, row = 0) => s.snapshot().workbook.cell(sheetId, {row, col: 0})?.hyperlink;
it("keeps an explicit foreign worksheet name available for authoring and navigation", async () => {
  const s = setup(); await s.createSheet("Other"); const other = s.snapshot().activeSheetId;
  const scope = {kind: "worksheet" as const, sheetId: other};
  await s.execute({kind: "name.setRange", name: "Foreign", sheetId: other, start: {row: 1, col: 1}, scope});
  await s.execute({kind: "cells.annotate", sheetId, writes: [{...cell, hyperlink: {kind: "namedRange", name: "Foreign", scope}}]});
  s.activateSheet(sheetId); expect(read(s).namedRangeNames).toContain("Foreign");
  await author(s, {tooltip: "Go"}); expect(link(s)).toMatchObject({name: "Foreign", scope, tooltip: "Go"});
  expect(destination(s.snapshot())).toEqual({ok: true, kind: "internal", sheetId: other, selection: {activeCell: {row: 1, col: 1}, ranges: [range(1, 1)]}});
});
it("preserves explicit workbook scope despite a same-name local range", async () => {
  const s = setup(), scope = {kind: "workbook" as const};
  await s.execute({kind: "name.setRange", name: "Place", sheetId, start: {row: 1, col: 2}});
  await s.execute({kind: "name.setRange", name: "Place", sheetId, start: {row: 3, col: 4}, scope: {kind: "worksheet", sheetId}});
  await s.pasteText("Go");
  await s.execute({kind: "cells.annotate", sheetId, writes: [{...cell, hyperlink: {kind: "namedRange", name: "Place", scope}}]});
  await author(s, {tooltip: "Updated"}); expect(link(s)).toMatchObject({scope, tooltip: "Updated"});
  expect(destination(s.snapshot())).toMatchObject({ok: true, sheetId, selection: {activeCell: {row: 1, col: 2}, ranges: [range(1, 2)]}});
});
it("normalizes bare host ports and rejects malformed or unsafe authored URLs", async () => {
  const s = setup(); await author(s, {displayText: "Local service", targetKind: "url", targetText: "example.com:8080/path"});
  expect(read(s).draft.targetText).toBe("https://example.com:8080/path");
  expect((await s.execute(read(s).removeCommand!)).status).toBe("committed");
  expect(read(s, {targetKind: "url", targetText: "https://%"})).toMatchObject({command: null, errorCode: "invalidUrl"});
  expect(read(s, {targetKind: "url", targetText: "javascript:alert(1)"})).toMatchObject({command: null, errorCode: "unsafeProtocol"});
});
it("authors distinct labels and targets with exact single-entry undo and redo", async () => {
  const s = setup(), before = s.snapshot();
  await author(s, {displayText: "Docs", targetKind: "url", targetText: "example.com/guide", tooltip: "Open the guide"});
  const created = s.snapshot(); expect(created.history.undoDepth).toBe(before.history.undoDepth + 1);
  expect(created.workbook.cell(sheetId, cell)).toMatchObject({input: "Docs", hyperlink: {kind: "external", target: "https://example.com/guide", display: "Docs", tooltip: "Open the guide"}});
  await author(s, {displayText: "Email support", targetKind: "email", targetText: "help@example.com", tooltip: ""});
  const updated = s.snapshot(); expect(updated.history.undoDepth).toBe(created.history.undoDepth + 1);
  expect(link(s)).toMatchObject({kind: "external", target: "mailto:help@example.com"}); expect(link(s)).not.toHaveProperty("tooltip");
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(created.workbook.document());
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(updated.workbook.document());
  expect((await s.execute(read(s).removeCommand!)).status).toBe("committed");
  expect(link(s)).toBeUndefined(); expect(s.snapshot().workbook.cell(sheetId, cell)?.input).toBe("Email support");
  expect(s.snapshot().history.undoDepth).toBe(updated.history.undoDepth + 1);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(updated.workbook.document());
});
it("resolves sheet, range and named links to exact internal selections", async () => {
  const s = setup(); await s.createSheet("Targets"); const other = s.snapshot().activeSheetId; s.activateSheet(sheetId);
  await author(s, {displayText: "Targets sheet", targetKind: "sheet", sheetId: other, targetText: ""});
  expect(link(s)).toMatchObject({kind: "range", sheetId: other, range: range(0, 0)});
  expect(destination(s.snapshot())).toEqual({ok: true, kind: "internal", sheetId: other, selection: {activeCell: {row: 0, col: 0}, ranges: [range(0, 0)]}});
  s.selectCell(sheetId, {row: 1, col: 0});
  await author(s, {displayText: "Jump", targetKind: "range", sheetId: other, targetText: "B2:C3"});
  expect(destination(s.snapshot())).toEqual({ok: true, kind: "internal", sheetId: other, selection: {activeCell: {row: 1, col: 1}, ranges: [range(1, 1, 2, 2)]}});
  await s.execute({kind: "name.setRange", name: "Landing", sheetId: other, start: {row: 3, col: 3}});
  await author(s, {displayText: "Named jump", targetKind: "namedRange", targetText: "Landing"});
  expect(destination(s.snapshot())).toEqual({ok: true, kind: "internal", sheetId: other, selection: {activeCell: {row: 3, col: 3}, ranges: [range(3, 3)]}});
});
it("returns safe external destinations with fragments and blocks unsafe imported protocols", async () => {
  const s = setup();
  await s.execute({kind: "cells.annotate", sheetId, writes: [{...cell, hyperlink: {kind: "external", target: "https://example.com", location: "section"}}]});
  let before = s.snapshot(); expect(destination(before)).toEqual({ok: true, kind: "external", url: "https://example.com#section"}); expect(s.snapshot()).toBe(before);
  await s.execute({kind: "cells.annotate", sheetId, writes: [{...cell, hyperlink: {kind: "external", target: "javascript:alert(1)"}}]});
  before = s.snapshot(); expect(destination(before)).toEqual({ok: false, code: "unsafeProtocol"}); expect(s.snapshot()).toBe(before);
});
it("preserves links on ordinary copy and cut but retains destination links for paste special", async () => {
  const s = setup(); await s.pasteText("Source");
  await s.execute({kind: "cells.annotate", sheetId, writes: [{...cell, hyperlink: {kind: "external", target: "https://source.example"}}]});
  s.copySelection(); s.selectCell(sheetId, {row: 1, col: 0});
  expect((await s.pasteClipboard()).status).toBe("committed"); expect(link(s, 1)).toMatchObject({target: "https://source.example"});
  for (const [index, mode] of (["values", "formula", "validation", "formats"] as const).entries()) {
    const row = index + 2, target = `https://destination-${mode}.example`;
    await s.execute({kind: "cells.write", sheetId, writes: [{row, col: 0, input: "Destination"}]});
    await s.execute({kind: "cells.annotate", sheetId, writes: [{row, col: 0, hyperlink: {kind: "external", target}}]});
    s.selectCell(sheetId, {row, col: 0});
    expect((await s.pasteSpecial({mode, operation: "none", transpose: false, skipBlanks: false})).status).not.toBe("rejected");
    expect(link(s, row)).toMatchObject({target});
  }
  await s.execute({kind: "cells.write", sheetId, writes: [{row: 7, col: 0, input: "Move me"}]});
  await s.execute({kind: "cells.annotate", sheetId, writes: [{row: 7, col: 0, hyperlink: {kind: "external", target: "https://move.example"}}]});
  s.selectCell(sheetId, {row: 7, col: 0}); s.cutSelection(); s.selectCell(sheetId, {row: 8, col: 0});
  const before = s.snapshot().workbook.document();
  expect((await s.pasteClipboard()).status).toBe("committed");
  expect(s.snapshot().workbook.cell(sheetId, {row: 7, col: 0})).toBeUndefined(); expect(link(s, 8)).toMatchObject({target: "https://move.example"});
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
});
