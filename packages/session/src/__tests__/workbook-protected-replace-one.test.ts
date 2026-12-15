import {afterEach, expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as permissions} from "@msheet/core/protection";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";

const sheetId = "sheet-1", locked = {sheetId, row: 0, col: 0};
const options = {query: "old", replacement: "new"};
const sessions: ReturnType<typeof createWorkbookSession>[] = [];
afterEach(() => {for (const session of sessions.splice(0)) session.dispose();});
async function fixture(unlock = true) {
  const session = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;}); sessions.push(session);
  expect((await session.pasteText("old\nold\nold")).status).toBe("committed");
  if (unlock) {
    session.goTo("A3");
    expect((await session.formatSelection({locked: false})).status).toBe("committed");
  }
  expect((await session.execute({kind: "sheet.protect", sheetId, definition: {permissions}})).status).toBe("committed");
  session.goTo("A1"); await session.clearHistory(); return session;
}

it.each([["replaceNext", "rows"], ["replaceAndFindNext", "rows"], ["replaceNext", "columns"], ["replaceAndFindNext", "columns"]] as const)("%s skips A1/A2, replaces A3, then reports protection without history or movement by %s", async (method, searchBy) => {
  const session = await fixture(), before = session.snapshot();
  expect(await session[method]({...options, searchBy})).toMatchObject({ok: true, replacementCount: 1, match: {address: "A3"}, nextMatch: undefined});
  const after = session.snapshot();
  expect([0, 1, 2].map(row => after.workbook.cell(sheetId, {row, col: 0})?.value)).toEqual(["old", "old", "new"]);
  expect(after.workbook.cells(sheetId, {start: {row: 0, col: 0}, end: {row: 2, col: 0}})).toHaveLength(3);
  expect(after.selection.activeCell).toEqual({row: 2, col: 0});
  expect(after.history).toEqual({undoDepth: 1, redoDepth: 0});
  expect(await session[method]({...options, searchBy})).toEqual({ok: false, code: "worksheetProtected"});
  expect(session.snapshot()).toBe(after);
  expect((await session.undo())?.status).toBe("committed");
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(session.snapshot().history).toEqual({undoDepth: 0, redoDepth: 1});
});

it.each([
  ["replaceMatch", "rows"], ["replaceAndFindNext", "rows"],
  ["replaceMatch", "columns"], ["replaceAndFindNext", "columns"],
] as const)("saved locked %s moves to A3 without writing in %s order", async (method, searchBy) => {
  const session = await fixture(), before = session.snapshot(), opts = {...options, searchBy};
  const result = method === "replaceMatch" ? await session.replaceMatch(locked, opts) : await session.replaceAndFindNext(opts, locked);
  expect(result).toMatchObject({ok: true, replacementCount: 0, match: {address: "A1"}, nextMatch: {address: "A3"}});
  const after = session.snapshot();
  expect(after.workbook).toBe(before.workbook); expect(after.workbook.revision).toBe(before.workbook.revision);
  expect(after.history).toEqual({undoDepth: 0, redoDepth: 0});
  expect(after.selection.activeCell).toEqual({row: 2, col: 0});
  expect(await session.replaceAndFindNext(opts, {sheetId, row: 2, col: 0})).toMatchObject({ok: true, replacementCount: 1, match: {address: "A3"}});
  expect(session.snapshot().workbook.cell(sheetId, {row: 2, col: 0})?.value).toBe("new");
});

it.each(["replaceMatch", "replaceAndFindNext"] as const)("saved locked %s with no next is terminal with unchanged revision, history and selection", async method => {
  const session = await fixture(false), before = session.snapshot();
  expect(method === "replaceMatch" ? await session.replaceMatch(locked, options) : await session.replaceAndFindNext(options, locked))
    .toEqual({ok: false, code: "worksheetProtected"});
  expect(session.snapshot().workbook.revision).toBe(before.workbook.revision);
  expect(session.snapshot().history).toEqual({undoDepth: 0, redoDepth: 0});
  expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
  expect(session.snapshot()).toBe(before);
});

it("Find Next and Find All retain locked cells; Replace All rejects all writes", async () => {
  const session = await fixture(); session.goTo("J10");
  expect(session.findNext({query: "old"})).toMatchObject({ok: true, match: {address: "A1"}});
  expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
  const all = session.findAll({query: "old"});
  expect(all.ok && all.matches.map(m => m.address)).toEqual(["A1", "A2", "A3"]);
  const before = session.snapshot();
  expect(await session.replaceAll(options)).toEqual({ok: false, code: "worksheetProtected"});
  expect(session.snapshot()).toBe(before);
});

it("queued saved locked move preserves later navigation and edit-only draft changes", async () => {
  const session = await fixture(), before = session.snapshot();
  const pending = session.replaceAndFindNext(options, locked);
  session.goTo("A3"); session.beginEdit("later draft");
  expect(await pending).toMatchObject({ok: true, replacementCount: 0, nextMatch: undefined});
  expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 0});
  expect(session.snapshot().editing?.input).toBe("later draft");
  const second = session.replaceMatch(locked, options); session.setEditInput("newer draft");
  expect(await second).toMatchObject({ok: true, replacementCount: 0, nextMatch: undefined});
  expect(session.snapshot().editing?.input).toBe("newer draft");
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toEqual({undoDepth: 0, redoDepth: 0});
});

it("only-locked detection retains selection range scope", async () => {
  const session = await fixture(); session.goTo("A1");
  expect(await session.replaceNext({...options, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}}))
    .toEqual({ok: false, code: "worksheetProtected"});
  const before = session.snapshot();
  expect(await session.replaceNext({...options, range: {start: {row: 3, col: 0}, end: {row: 4, col: 0}}}))
    .toEqual({ok: false, code: "noMatch"});
  expect(session.snapshot()).toBe(before);
});

it("column-level unlock reaches B1 on a protected sheet", async () => {
  const seed = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;});
  expect((await seed.pasteText("old\told")).status).toBe("committed");
  const document = seed.snapshot().workbook.document(); seed.dispose();
  const loaded = loadWorkbookSession({...document, sheets: {...document.sheets, [sheetId]: {...document.sheets[sheetId],
    columnFormats: [{start: 1, end: 1, format: {locked: false}}], protection: {permissions},
  }}}, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session; sessions.push(session);
  expect(await session.replaceAndFindNext(options)).toMatchObject({ok: true, replacementCount: 1, match: {address: "B1"}});
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.value).toBe("old");
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})?.value).toBe("new");
  expect(session.snapshot().history).toEqual({undoDepth: 1, redoDepth: 0});
});

it("locked pivot-only matches keep pivot precedence and return noMatch", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;}); sessions.push(session);
  expect((await session.pasteText("Label\tSales\nold\t10")).status).toBe("committed");
  expect((await session.execute({kind: "pivot.create", sheetId, name: "Labels", anchor: {row: 8, col: 4},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, fieldIds: ["label", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["label"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  expect((await session.execute({kind: "sheet.protect", sheetId, definition: {permissions}})).status).toBe("committed");
  await session.clearHistory();
  const opts = {...options, range: {start: {row: 8, col: 4}, end: {row: 11, col: 5}}}, before = session.snapshot();
  expect(before.workbook.findCells(opts).map(m => m.address)).toEqual(["E10"]);
  expect(await session.replaceNext(opts)).toEqual({ok: false, code: "noMatch"});
  expect(await session.replaceMatch({sheetId, row: 9, col: 4}, opts)).toEqual({ok: false, code: "noMatch"});
  expect(session.snapshot()).toBe(before);
});

it("advance skips locked matches and wraps among unlocked matches", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;}); sessions.push(session);
  expect((await session.pasteText("old\nold\nold\nold")).status).toBe("committed");
  for (const address of ["A1", "A4"]) {
    session.goTo(address); expect((await session.formatSelection({locked: false})).status).toBe("committed");
  }
  expect((await session.execute({kind: "sheet.protect", sheetId, definition: {permissions}})).status).toBe("committed");
  session.goTo("A1"); await session.clearHistory();
  expect(await session.replaceAndFindNext(options, locked)).toMatchObject({ok: true, replacementCount: 1, nextMatch: {address: "A4"}});
  expect(session.snapshot().selection.activeCell).toEqual({row: 3, col: 0});
  expect(await session.replaceAndFindNext({query: "old", replacement: "old"}, {sheetId, row: 3, col: 0}))
    .toMatchObject({ok: true, replacementCount: 0, nextMatch: {address: "A4"}});
  expect(session.snapshot().history).toEqual({undoDepth: 1, redoDepth: 0});
  expect([0, 1, 2, 3].map(row => session.snapshot().workbook.cell(sheetId, {row, col: 0})?.value)).toEqual(["new", "old", "old", "old"]);
});

it.each([["rows", "B1", "A2"], ["columns", "A2", "B1"]] as const)("choice and advance skip locks in %s traversal order", async (searchBy, first, next) => {
  const session = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;}); sessions.push(session);
  expect((await session.pasteText("old\told\nold\told")).status).toBe("committed");
  for (const address of ["B1", "A2"]) {
    session.goTo(address); expect((await session.formatSelection({locked: false})).status).toBe("committed");
  }
  expect((await session.execute({kind: "sheet.protect", sheetId, definition: {permissions}})).status).toBe("committed");
  session.goTo("A1"); await session.clearHistory();
  expect(await session.replaceAndFindNext({...options, searchBy})).toMatchObject({ok: true, replacementCount: 1, match: {address: first}, nextMatch: {address: next}});
  expect(session.snapshot().history).toEqual({undoDepth: 1, redoDepth: 0});
  expect([0, 1].map(row => session.snapshot().workbook.cell(sheetId, {row, col: row})?.value)).toEqual(["old", "old"]);
});

it("saved blocked target exhaustion uses the original range, and stale locked targets do not advance", async () => {
  const session = await fixture(), before = session.snapshot();
  expect(await session.replaceMatch(locked, {...options, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}}))
    .toEqual({ok: false, code: "worksheetProtected"});
  expect(await session.replaceMatch(locked, {...options, range: {start: {row: 3, col: 0}, end: {row: 4, col: 0}}}))
    .toEqual({ok: false, code: "noMatch"});
  expect(await session.replaceMatch(locked, {query: "absent", replacement: "new"})).toEqual({ok: false, code: "noMatch"});
  expect(await session.replaceMatch({sheetId, row: 10, col: 0}, options)).toEqual({ok: false, code: "noMatch"});
  expect(session.snapshot()).toBe(before);
});

async function limitedLockedFixture(count: number, loadOptions: Parameters<typeof loadWorkbookSession>[1]) {
  const seed = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;});
  try {
    expect((await seed.execute({kind: "cells.write", sheetId,
      writes: Array.from({length: count}, (_, row) => ({row, col: 0, input: "old"}))})).status).toBe("committed");
    expect((await seed.execute({kind: "sheet.protect", sheetId, definition: {permissions}})).status).toBe("committed");
    const loaded = loadWorkbookSession(seed.snapshot().workbook.document(), loadOptions, error => {throw error;});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    sessions.push(loaded.session); return loaded.session;
  } finally {seed.dispose();}
}

it.each(["replaceNext", "replaceMatch", "replaceAndFindNext"] as const)("%s shares the three-cell scan budget with locked classification", async method => {
  // Three candidate reads fit; classifying the three protected matches needs three more.
  const session = await limitedLockedFixture(3, {calculationLimits: {maxCellReads: 3}}), before = session.snapshot();
  expect(before.workbook.findCells({query: "old"}).map(m => m.address)).toEqual(["A1", "A2", "A3"]);
  expect(() => before.workbook.findCells({query: "old", replaceableOnly: true})).toThrow("Calculation limit exceeded: maxCellReads");
  const result = method === "replaceMatch" ? await session.replaceMatch(locked, options)
    : method === "replaceAndFindNext" ? await session.replaceAndFindNext(options, locked) : await session.replaceNext(options);
  expect(result).toEqual({ok: false, code: "calculationLimit"});
  expect(session.snapshot()).toBe(before);
  expect(before.history).toEqual({undoDepth: 0, redoDepth: 0});
  expect(before.selection.activeCell).toEqual({row: 0, col: 0});
  expect([0, 1, 2].map(row => before.workbook.cell(sheetId, {row, col: 0})?.value)).toEqual(["old", "old", "old"]);
});

it("Replace All uses three proposal reads and reaches guarded protection rejection without classifying locks", async () => {
  // The proposal uses three reads; the separate write guard rejects after two reads.
  const session = await limitedLockedFixture(3, {calculationLimits: {maxCellReads: 3}}), before = session.snapshot();
  expect(await session.replaceAll(options)).toEqual({ok: false, code: "worksheetProtected"});
  expect(before.workbook.findReplacements(options).map(r => [r.match.address, r.input, r.count]))
    .toEqual([["A1", "new", 1], ["A2", "new", 1], ["A3", "new", 1]]);
  expect(session.snapshot()).toBe(before);
  expect(before.history).toEqual({undoDepth: 0, redoDepth: 0});
  expect(before.selection.activeCell).toEqual({row: 0, col: 0});
});

it.each(["replaceMatch", "replaceAndFindNext"] as const)("saved sole locked %s is terminal before materializing a 600-character replacement", async method => {
  const session = await limitedLockedFixture(1, {calculationLimits: {maxMaterializedCells: 100}}), before = session.snapshot();
  expect(before.workbook.findCells({query: "old"}).map(m => m.address)).toEqual(["A1"]);
  const opts = {query: "old", replacement: "x".repeat(600)};
  expect(method === "replaceMatch" ? await session.replaceMatch(locked, opts) : await session.replaceAndFindNext(opts, locked))
    .toEqual({ok: false, code: "worksheetProtected"});
  expect(session.snapshot()).toBe(before);
  expect(before.workbook.cell(sheetId, {row: 0, col: 0})?.value).toBe("old");
  expect(before.history).toEqual({undoDepth: 0, redoDepth: 0});
  expect(before.selection.activeCell).toEqual({row: 0, col: 0});
});

async function workbookScopeFixture(unlock: boolean) {
  const session = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;}); sessions.push(session);
  expect((await session.createSheet("Other")).status).toBe("committed");
  const other = session.snapshot().activeSheetId;
  expect((await session.pasteText(unlock ? "old\nold" : "old")).status).toBe("committed");
  if (unlock) {
    session.goTo("A2"); expect((await session.formatSelection({locked: false})).status).toBe("committed");
  }
  expect((await session.execute({kind: "sheet.protect", sheetId: other, definition: {permissions}})).status).toBe("committed");
  expect(session.goTo("Sheet1!A1").ok).toBe(true);
  await session.clearHistory(); return {session, other};
}

it("workbook choice reports the other sheet's locked match while sheet choice has no match", async () => {
  const {session, other} = await workbookScopeFixture(false), before = session.snapshot();
  expect(before.workbook.sheets).toHaveLength(2);
  expect(before.workbook.findCells({query: "old", within: "workbook"}).map(m => m.label)).toEqual(["Other!A1"]);
  expect(await session.replaceNext({...options, within: "workbook"})).toEqual({ok: false, code: "worksheetProtected"});
  expect(await session.replaceNext({...options, within: "sheet"})).toEqual({ok: false, code: "noMatch"});
  expect(session.snapshot()).toBe(before);
  expect(before.workbook.cell(other, {row: 0, col: 0})?.value).toBe("old");
  expect(before.history).toEqual({undoDepth: 0, redoDepth: 0});
  expect(before.activeSheetId).toBe(sheetId);
  expect(before.selection.activeCell).toEqual({row: 0, col: 0});
});

it("a locked match on a hidden protected sheet does not report protection", async () => {
  const {session, other} = await workbookScopeFixture(false);
  expect((await session.execute({kind: "sheet.setVisibility", sheetId: other, visibility: "hidden"})).status).toBe("committed");
  await session.clearHistory(); const before = session.snapshot();
  expect(before.workbook.findCells({query: "old", within: "workbook"}).map(m => m.label)).toEqual(["Other!A1"]);
  expect(await session.replaceNext({...options, within: "workbook"})).toEqual({ok: false, code: "noMatch"});
  expect(session.snapshot()).toBe(before);
  expect(before.workbook.cell(other, {row: 0, col: 0})?.value).toBe("old");
});

it.each(["initial", "saved-blocked"] as const)("workbook %s choice reaches the other sheet's unlocked match", async path => {
  const {session, other} = await workbookScopeFixture(true), before = session.snapshot();
  expect(before.workbook.sheets).toHaveLength(2);
  expect(before.workbook.findCells({query: "old", within: "workbook"}).map(m => m.label)).toEqual(["Other!A1", "Other!A2"]);
  const opts = {...options, within: "workbook" as const};
  const result = path === "initial" ? await session.replaceNext(opts)
    : await session.replaceMatch({sheetId: other, row: 0, col: 0}, opts);
  expect(result).toMatchObject(path === "initial"
    ? {ok: true, replacementCount: 1, match: {label: "Other!A2"}}
    : {ok: true, replacementCount: 0, match: {label: "Other!A1"}, nextMatch: {label: "Other!A2"}});
  const after = session.snapshot();
  expect(after.activeSheetId).toBe(other);
  expect(after.selection.activeCell).toEqual({row: 1, col: 0});
  expect([0, 1].map(row => after.workbook.cell(other, {row, col: 0})?.value))
    .toEqual(path === "initial" ? ["old", "new"] : ["old", "old"]);
  expect(after.history).toEqual(path === "initial" ? {undoDepth: 1, redoDepth: 0} : {undoDepth: 0, redoDepth: 0});
  if (path === "saved-blocked") expect(after.workbook).toBe(before.workbook);
});
