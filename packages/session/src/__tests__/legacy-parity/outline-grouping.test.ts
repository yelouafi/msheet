import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {createWorkbookSession, loadWorkbookSession, type WorkbookSession, type WorkbookSessionCommand} from "../../workbook-session";
const sheetId = "sheet-1";
const range = (row: number, col: number) => ({start: {row, col}, end: {row, col}});
const create = () => createWorkbookSession({rows: 12, cols: 8, formulaFunctionPacks: [aggregates]}, () => {});
async function commit(session: WorkbookSession, command: WorkbookSessionCommand, committed?: () => void) {
  const before = session.snapshot(), result = await session.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  committed?.();
  const after = session.snapshot();
  expect((await session.undo())?.status).toBe("committed");
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect((await session.redo())?.status).toBe("committed");
  expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  const loaded = loadWorkbookSession(JSON.parse(JSON.stringify(after.workbook.document())), {formulaFunctionPacks: [aggregates]}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.session.snapshot().workbook.document()).toEqual(after.workbook.document());}
  finally {loaded.session.dispose();}
}
const group = (axis: "row" | "column", start: number, count: number): WorkbookSessionCommand =>
  ({kind: "outline.create", sheetId, axis, start, end: start + count - 1, collapsed: false});
const groups = (session: WorkbookSession, axis: "row" | "column") => session.snapshot().workbook.sheet(sheetId)[axis === "row" ? "rowGroups" : "columnGroups"];
const hidden = (session: WorkbookSession, row: number, col: number) => session.snapshot().workbook.visibleRanges(sheetId, [range(row, col)]).length === 0;
async function collapse(session: WorkbookSession, axis: "row" | "column", groupId: string, collapsed: boolean) {
  await commit(session, {kind: "outline.setCollapsed", sheetId, axis, groupId, collapsed});
}
it("creates strictly nested durable groups and derives collapsed visibility", async () => {
  const session = create();
  try {
    await commit(session, group("row", 1, 5)); await commit(session, group("row", 2, 2));
    const beforeInvalid = session.snapshot().workbook;
    expect(await session.execute(group("row", 4, 4))).toMatchObject({status: "rejected", code: "invalidOutline"});
    expect(session.snapshot().workbook).toBe(beforeInvalid);
    await commit(session, group("column", 1, 3));
    const rows = groups(session, "row"), column = groups(session, "column")[0];
    expect(rows).toMatchObject([{start: 1, end: 5, collapsed: false}, {start: 2, end: 3, collapsed: false}]);
    await collapse(session, "row", rows[1].id, true);
    expect([2, 3].map(row => hidden(session, row, 0))).toEqual([true, true]);
    // Legacy hideRows is a semantic visibility request, now owned by session.
    session.select(sheetId, {activeCell: {row: 2, col: 0}, ranges: [range(2, 0)]});
    const beforeHide = session.snapshot().workbook;
    expect((await session.execute({kind: "session.setSelectedAxisVisibility", axis: "row", operation: "hide"})).status).toBe("unchanged");
    expect(session.snapshot().workbook).toBe(beforeHide);
    session.selectCell(sheetId, {row: 4, col: 0});
    await commit(session, {kind: "session.setSelectedAxisVisibility", axis: "row", operation: "hide"});
    await collapse(session, "row", rows[1].id, false);
    expect(hidden(session, 2, 0)).toBe(false); expect(hidden(session, 4, 0)).toBe(true);
    await collapse(session, "column", column.id, true);
    expect([1, 2, 3].map(col => hidden(session, 0, col))).toEqual([true, true, true]);
  } finally {session.dispose();}
});
it("transforms group ranges through structural edits and copies metadata", async () => {
  const session = create();
  try {
    await commit(session, group("row", 2, 3)); await commit(session, group("column", 1, 2));
    await commit(session, {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 3, count: 1});
    expect(groups(session, "row")[0]).toMatchObject({start: 2, end: 5});
    await commit(session, {kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "delete", index: 1, count: 1});
    expect(groups(session, "column")[0]).toMatchObject({start: 1, end: 1});
    await commit(session, {kind: "sheet.duplicate", sheetId, beforeSheetId: null});
    const copy = session.snapshot().workbook.sheet("sheet-2");
    // Copied owners receive globally unique replacement identities.
    for (const axis of ["row", "column"] as const) {
      const source = groups(session, axis), copied = copy[axis === "row" ? "rowGroups" : "columnGroups"];
      expect(copied.map(({id, ...metadata}) => metadata)).toEqual(source.map(({id, ...metadata}) => metadata));
      expect(copied.map(item => item.id)).not.toEqual(source.map(item => item.id));
    }
    expect(new Set([...groups(session, "row"), ...groups(session, "column"), ...copy.rowGroups, ...copy.columnGroups].map(group => group.id)).size).toBe(4);
  } finally {session.dispose();}
});
it("applies Excel-style outline depth levels in one mutation", async () => {
  const session = create();
  async function level(level: number) {
    let seen = session.snapshot().workbook.revision, publications = 0;
    const unsubscribe = session.subscribe(snapshot => {if (snapshot.workbook.revision !== seen) {seen = snapshot.workbook.revision; publications++;}});
    try {await commit(session, {kind: "session.setOutlineLevel", sheetId, axis: "row", level, expectedRevision: session.snapshot().workbook.revision},
      () => {expect(publications).toBe(1); unsubscribe();});} finally {unsubscribe();}
  }
  try {
    await commit(session, group("row", 1, 6)); await commit(session, group("row", 2, 2));
    await level(2);
    expect(groups(session, "row")).toMatchObject([{start: 1, end: 6, collapsed: false}, {start: 2, end: 3, collapsed: true}]);
    await level(1); expect(groups(session, "row").every(group => group.collapsed)).toBe(true);
    await level(3); expect(groups(session, "row").every(group => !group.collapsed)).toBe(true);
    const before = session.snapshot().workbook;
    expect(await session.execute({kind: "session.setOutlineLevel", sheetId, axis: "row", level: 4, expectedRevision: before.revision}))
      .toMatchObject({status: "rejected", code: "invalidOutlineSelection"});
    expect(session.snapshot().workbook).toBe(before);
  } finally {session.dispose();}
});
it("round-trips outline metadata through a detached workbook document", async () => {
  const session = create();
  try {
    await commit(session, group("row", 1, 3)); const original = groups(session, "row")[0];
    await collapse(session, "row", original.id, true);
    const loaded = loadWorkbookSession(JSON.parse(JSON.stringify(session.snapshot().workbook.document())), {formulaFunctionPacks: [aggregates]}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      expect(groups(loaded.session, "row")).toEqual([{...original, collapsed: true}]);
      expect([1, 2, 3].map(row => hidden(loaded.session, row, 0))).toEqual([true, true, true]);
    } finally {loaded.session.dispose();}
  } finally {session.dispose();}
});
it("recalculates hidden-row-aware formulas when an outline toggles", async () => {
  const session = create();
  try {
    for (const [row, input] of ["1", "2", "3", "=SUBTOTAL(109,A1:A3)"].entries())
      await commit(session, {kind: "cells.write", sheetId, writes: [{row, col: 0, input}]});
    const subtotal = () => session.snapshot().workbook.cell(sheetId, {row: 3, col: 0})?.value;
    expect(subtotal()).toEqual({kind: "number", value: 6});
    await commit(session, group("row", 0, 2)); const outline = groups(session, "row")[0];
    await collapse(session, "row", outline.id, true); expect(subtotal()).toEqual({kind: "number", value: 3});
    await collapse(session, "row", outline.id, false); expect(subtotal()).toEqual({kind: "number", value: 6});
  } finally {session.dispose();}
});
