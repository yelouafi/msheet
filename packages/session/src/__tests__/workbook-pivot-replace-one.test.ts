import {afterEach, expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookFormulaBarReadModel} from "../workbook-formula-bar";
import {getWorkbookTextToColumnsReadModel} from "../workbook-text-to-columns";
import {executeWorkbookFindCommand} from "../workbook-find-command";

const sheetId = "sheet-1", pivot = {sheetId, row: 9, col: 4}, later = {sheetId, row: 19, col: 6};
const options = {query: "2024", replacement: "2026"};
const sessions: ReturnType<typeof createWorkbookSession>[] = [];
afterEach(() => {for (const session of sessions.splice(0)) session.dispose();});
async function fixture(extra = false) {
  const session = createWorkbookSession({rows: 50, cols: 15}, error => {throw error;}); sessions.push(session);
  expect((await session.pasteText("Date\tSales\n2024-01-01\t10\n2024-02-01\t20\n2025-01-01\t30")).status).toBe("committed");
  expect((await session.execute({kind: "pivot.create", name: "Dates", sheetId, anchor: {row: 8, col: 4},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, fieldIds: ["date", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["date"], columnFieldIds: [], filters: [], dateGroupings: [{fieldId: "date", levels: ["year"]}],
      measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  if (extra) expect((await session.execute({kind: "cells.write", sheetId, writes: [{...later, input: "x2024"}]})).status).toBe("committed");
  session.goTo("A1"); await session.clearHistory();
  return session;
}
const pivotRange = {start: {row: 8, col: 4}, end: {row: 11, col: 5}};

it("single Replace exhausts ordinary dates without selecting pivot output; Find still selects and lists it", async () => {
  const session = await fixture(), before = session.snapshot(), cells = before.workbook.cells(sheetId, pivotRange);
  expect(cells).toHaveLength(8);
  expect(await session.replaceAndFindNext(options)).toMatchObject({ok: true, replacementCount: 1, match: {address: "A2"}, nextMatch: {address: "A3"}});
  expect(await session.replaceAndFindNext(options, {sheetId, row: 2, col: 0})).toMatchObject({ok: true, replacementCount: 1, match: {address: "A3"}, nextMatch: undefined});
  expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 0});
  const exhausted = session.snapshot();
  expect(await session.replaceAndFindNext(options)).toEqual({ok: false, code: "noMatch"});
  expect(session.snapshot()).toBe(exhausted);
  expect(exhausted.workbook.cells(sheetId, pivotRange)).toEqual(cells);
  expect(exhausted.history).toMatchObject({undoDepth: 2, redoDepth: 0});
  session.goTo("A1");
  expect(session.findNext({query: "2024"})).toMatchObject({ok: true, match: {address: "E10"}});
  expect(session.snapshot().selection.activeCell).toEqual({row: 9, col: 4});
  const all = session.findAll({query: "202?"});
  expect(all.ok && all.matches.map(match => match.address)).toEqual(["A2", "A3", "A4", "E10", "E11"]);
  expect((await session.undo())?.status).toBe("committed");
  expect(session.snapshot().history).toMatchObject({undoDepth: 1, redoDepth: 1});
  expect(session.snapshot().workbook.cellEditorInput(sheetId, {row: 2, col: 0})).toBe("2/1/2024");
  expect((await session.undo())?.status).toBe("committed");
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
});

it.each(["rows", "columns"] as const)("Replace navigation skips pivot output and wraps by %s", async searchBy => {
  const session = await fixture(true), opts = {...options, searchBy};
  expect(await session.replaceAndFindNext(opts, {sheetId, row: 2, col: 0})).toMatchObject({ok: true, match: {address: "A3"}, nextMatch: {address: "G20"}});
  expect(session.snapshot().selection.activeCell).toEqual({row: 19, col: 6});
  expect(await session.replaceAndFindNext(opts, later)).toMatchObject({ok: true, match: {address: "G20"}, nextMatch: {address: "A2"}});
  expect(session.snapshot().workbook.cell(sheetId, later)?.value).toBe("x2026");
  expect(session.snapshot().history).toMatchObject({undoDepth: 2, redoDepth: 0});
});

it.each(["rows", "columns"] as const)("replaceNext from A4 skips pivot output by %s", async searchBy => {
  const session = await fixture(true); session.goTo("A4");
  expect(await session.replaceNext({...options, searchBy})).toMatchObject({ok: true, replacementCount: 1, match: {address: "G20"}});
  expect(session.snapshot().selection.activeCell).toEqual({row: 19, col: 6});
  expect(session.snapshot().workbook.cell(sheetId, pivot)?.value).toBe("2024");
  expect(session.snapshot().history).toMatchObject({undoDepth: 1, redoDepth: 0});
});

it.each([
  ["replaceMatch", "rows"], ["replaceAndFindNext", "rows"],
  ["replaceMatch", "columns"], ["replaceAndFindNext", "columns"],
] as const)("saved pivot %s moves without writing by %s, then replaces the saved ordinary match", async (method, searchBy) => {
  const session = await fixture(true), before = session.snapshot(), opts = {...options, searchBy};
  const result = method === "replaceMatch" ? await session.replaceMatch(pivot, opts) : await session.replaceAndFindNext(opts, pivot);
  expect(result).toMatchObject({ok: true, replacementCount: 0, match: {address: "E10"}, nextMatch: {address: "G20"}});
  expect(result.ok && result.nextMatch?.address).toBe("G20");
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toBe(before.history);
  expect(session.snapshot().selection.activeCell).toEqual({row: 19, col: 6});
  expect(await session.replaceAndFindNext(opts, later)).toMatchObject({ok: true, replacementCount: 1, match: {address: "G20"}, nextMatch: {address: "A2"}});
  expect(session.snapshot().workbook.cell(sheetId, later)?.value).toBe("x2026");
  expect(session.snapshot().history).toMatchObject({undoDepth: 1, redoDepth: 0});
  expect((await session.undo())?.status).toBe("committed");
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
});

it("saved pivot with no replaceable match rejects without moving or history", async () => {
  const session = await fixture(); await session.replaceAll(options); session.goTo("A1");
  const before = session.snapshot();
  expect(await session.replaceMatch(pivot, options)).toEqual({ok: false, code: "noMatch"});
  expect(session.snapshot()).toBe(before);
});

it("stale saved ordinary target rejects even with another ordinary match present", async () => {
  const session = await fixture(true);
  expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "unrelated"}]})).status).toBe("committed");
  const before = session.snapshot();
  expect(await session.replaceAndFindNext(options, {sheetId, row: 1, col: 0})).toEqual({ok: false, code: "noMatch"});
  expect(session.snapshot()).toBe(before);
  expect(before.workbook.cell(sheetId, later)?.value).toBe("x2024");
});

it("year pivot formula bar, F2 and Text to Columns use plain text; copy retains a text literal and pivot edits reject", async () => {
  const session = await fixture(); session.goTo("E10");
  expect(getWorkbookFormulaBarReadModel(session.snapshot()).input).toBe("2024");
  expect(getWorkbookTextToColumnsReadModel(session.snapshot(), {delimiter: ","}).preview)
    .toEqual({rowCount: 1, columnCount: 1, rows: [["2024"]], rowsTruncated: false, columnsTruncated: false});
  session.beginEdit();
  expect(session.snapshot().editing?.input).toBe("2024");
  const before = session.snapshot();
  expect(await session.commitEdit()).toMatchObject({status: "rejected", code: "pivotResultCell"});
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toBe(before.history);
  session.cancelEdit();
  expect(session.copySelection().status).toBe("copied"); session.goTo("H1");
  expect((await session.pasteClipboard()).status).toBe("committed");
  expect(session.snapshot().workbook.cellEditorInput(sheetId, {row: 0, col: 7})).toBe("'2024");
  session.beginEdit(); expect(session.snapshot().editing?.input).toBe("'2024");
  expect((await session.commitEdit())?.status).toBe("committed");
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 7})?.value).toBe("2024");
});

it("queued saved pivot move preserves later navigation and editing without publishing a next match", async () => {
  const session = await fixture(true), before = session.snapshot();
  const pending = session.replaceAndFindNext(options, pivot);
  session.goTo("J30"); session.beginEdit("later draft");
  expect(await pending).toMatchObject({ok: true, replacementCount: 0, match: {address: "E10"}, nextMatch: undefined});
  expect(session.snapshot().selection.activeCell).toEqual({row: 29, col: 9});
  expect(session.snapshot().editing?.input).toBe("later draft");
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toBe(before.history);
});

it("queued saved pivot replaceMatch preserves an edit-only draft change without publishing a next match", async () => {
  const session = await fixture(true);
  session.beginEdit("first");
  const before = session.snapshot();
  const pending = session.replaceMatch(pivot, options);
  session.setEditInput("second");
  const edited = session.snapshot();
  expect(await pending).toMatchObject({ok: true, replacementCount: 0, match: {address: "E10"}, nextMatch: undefined});
  const after = session.snapshot();
  expect(after.editing).toBe(edited.editing);
  expect(after.editing?.input).toBe("second");
  expect(after.selection).toEqual(before.selection);
  expect(after.selection.activeCell).toEqual({row: 0, col: 0});
  expect(after.workbook).toBe(before.workbook);
  expect(after.history).toBe(before.history);
  expect(after.history).toEqual({undoDepth: 0, redoDepth: 0});
});

it.each(["replaceNext", "replaceMatch"] as const)("%s chooses and advances without materializing every replacement", async kind => {
  const session = createWorkbookSession({rows: 30, cols: 2, calculationLimits: {maxMaterializedCells: 10000}}, error => {throw error;});
  sessions.push(session);
  expect((await session.execute({kind: "cells.write", sheetId,
    writes: Array.from({length: 20}, (_, index) => ({row: index + 1, col: 0, input: "old"}))})).status).toBe("committed");
  await session.clearHistory();
  const found = session.findAll({query: "old"});
  expect(found.ok && found.matches.length).toBe(20);
  if (!found.ok) throw new Error("Expected ordinary matches.");
  const opts = {query: "old", replacement: "x".repeat(600)};
  // Choice costs 310 materialized cells (308 after the write). Preparing all
  // replacements costs 13,070 (12,430 after), above the 10,000 read budget.
  const result = await executeWorkbookFindCommand(session, kind === "replaceNext"
    ? {kind, options: opts} : {kind, match: found.matches[0], options: opts});
  expect(result).toMatchObject({ok: true, replacementCount: 1, match: {address: "A2"}, nextMatch: {address: "A3"}});
  const after = session.snapshot();
  expect(after.workbook.cellEditorInput(sheetId, {row: 1, col: 0})).toBe("x".repeat(600));
  expect(after.workbook.cellEditorInput(sheetId, {row: 2, col: 0})).toBe("old");
  expect(after.workbook.cells(sheetId, {start: {row: 0, col: 0}, end: {row: 20, col: 0}})).toHaveLength(20);
  expect(after.workbook.findCells({sheetId, query: "old"})).toHaveLength(19);
  expect(after.selection.activeCell).toEqual({row: 2, col: 0});
  expect(after.history).toEqual({undoDepth: 1, redoDepth: 0});
});

it("queued ordinary Replace does not publish an advanced match after later navigation", async () => {
  const session = await fixture(true);
  const pending = session.replaceAndFindNext(options, {sheetId, row: 1, col: 0}); session.goTo("J30");
  expect(await pending).toMatchObject({ok: true, replacementCount: 1, match: {address: "A2"}, nextMatch: undefined});
  expect(session.snapshot().selection.activeCell).toEqual({row: 29, col: 9});
  expect(session.snapshot().workbook.cellEditorInput(sheetId, {row: 1, col: 0})).toBe("1/1/2026");
  expect(session.snapshot().history).toMatchObject({undoDepth: 1, redoDepth: 0});
});
