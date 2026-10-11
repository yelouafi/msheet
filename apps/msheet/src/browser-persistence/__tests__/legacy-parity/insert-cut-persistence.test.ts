import {expect, it, vi} from "vitest";
import type {WorkbookSession, WorkbookSessionCommand} from "@msheet/session/runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {openPersistedWorkbookSession, type WorkbookPersistenceState} from "../../workbook-session-persistence";
const sheetId = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
async function commit(session: WorkbookSession, command: WorkbookSessionCommand) {
  const result = await session.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result;
}
async function fixture(stage: "storage" | "serialization", rows = 8, cols = 8) {
  let saved: Uint8Array | null = null, fail = false;
  const error = Error("disk unavailable"), onError = vi.fn(), states: WorkbookPersistenceState[] = [];
  const backend = {load: async () => saved, save: vi.fn(async (raw: Uint8Array) => {
    if (fail && stage === "storage") throw error;
    saved = raw;
  })};
  const adapter = new RuntimeMsheetFormatAdapter({});
  const owner = await openPersistedWorkbookSession({backend, runtime: {rows, cols}, onError, onState: state => states.push(state),
    exportDocument: async document => {if (fail && stage === "serialization") throw error; return (await adapter.export(document)).bytes;}});
  return {owner, backend, states, onError, error, saved: () => saved, fail: (value: boolean) => {fail = value;},
    reopen: () => openPersistedWorkbookSession({backend, runtime: {}, onError, onState: () => {}})};
}
// The original engine fixtures rolled back on synchronous persistence throws.
// This host contract intentionally keeps the commit and retries its saved form;
// this explicitly migrates the legacy save-failure contract, not its rollback result.
it.each(["storage", "serialization"] as const)("recovers an insert-cut %s failure without changing the committed workbook or history", async stage => {
  const f = await fixture(stage), session = f.owner.session;
  try {
    await commit(session, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "source"}, {row: 4, col: 4, input: "lane"}]});
    await f.owner.flush(); f.backend.save.mockClear();
    const revision = session.snapshot().workbook.revision;
    let observed = revision;
    const publications: number[] = [];
    const unsubscribe = session.subscribe(snapshot => {if (snapshot.workbook.revision !== observed) {observed = snapshot.workbook.revision; publications.push(observed);}});
    try {
      await commit(session, {kind: "range.move", sourceSheetId: sheetId, sourceRange: range(0, 0), targetSheetId: sheetId,
        targetStart: {row: 4, col: 4}, targetPlacement: {kind: "insertCells", shift: "down"}});
      await f.owner.flush();
      expect(session.snapshot().workbook.revision).toBe(revision + 1);
      expect(publications).toEqual([revision + 1]);
      expect(f.backend.save).toHaveBeenCalledTimes(1);
      expect(session.snapshot().workbook.cell(sheetId, {row: 5, col: 4})?.input).toBe("lane");
      await commit(session, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "second"}]});
      await f.owner.flush();
      const before = session.snapshot(), savedBefore = f.saved();
      f.fail(true); publications.length = 0;
      await commit(session, {kind: "range.move", sourceSheetId: sheetId, sourceRange: range(0, 0), targetSheetId: sheetId,
        targetStart: {row: 2, col: 2}, targetPlacement: {kind: "insertCells", shift: "right"}});
      const after = session.snapshot();
      await f.owner.flush();
      expect(f.states.at(-1)).toBe("error");
      expect(f.onError).toHaveBeenCalledExactlyOnceWith(f.error);
      expect(f.saved()).toBe(savedBefore);
      expect(session.snapshot()).toBe(after);
      expect(after.workbook.revision).toBe(before.workbook.revision + 1);
      expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
      expect(publications).toEqual([after.workbook.revision]);
      expect(after.workbook.cell(sheetId, {row: 2, col: 2})?.input).toBe("second");
      expect(after.workbook.cell(sheetId, {row: 0, col: 0})).toBeUndefined();
      f.fail(false); f.owner.retry(); f.owner.retry(); await f.owner.flush();
      expect(f.states.at(-1)).toBe("saved");
      expect(session.snapshot()).toBe(after);
      expect(publications).toEqual([after.workbook.revision]);
      const reloaded = await f.reopen();
      try {expect(reloaded.session.snapshot().workbook.document()).toEqual(after.workbook.document());}
      finally {reloaded.dispose(); await reloaded.flush();}
      await session.undo(); await f.owner.flush();
      expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
      const undone = await f.reopen();
      try {expect(undone.session.snapshot().workbook.document()).toEqual(before.workbook.document());}
      finally {undone.dispose(); await undone.flush();}
    } finally {unsubscribe();}
  } finally {f.owner.dispose(); await f.owner.flush();}
});
it("retains the shifted Pivot source and report after a failed save, and retries the current undone version", async () => {
  const f = await fixture("storage", 20, 12), session = f.owner.session;
  try {
    const values = [["Region", "Sales"], ["East", "10"], ["West", "20"]];
    await commit(session, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "new-a"}, {row: 0, col: 1, input: "new-b"},
      ...values.flatMap((entries, row) => entries.map((input, col) => ({row: row + 4, col: col + 4, input})))]});
    const fields = ["insert-cut-pivot-source:field:1", "insert-cut-pivot-source:field:2"];
    await commit(session, {kind: "pivot.create", sheetId, name: "Pivot", anchor: {row: 12, col: 0},
      source: {kind: "range", sheetId, range: range(4, 4, 6, 5), refreshPolicy: "onSourceChange", fieldIds: fields},
      definition: {rowFieldIds: [fields[0]], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", caption: "Sum of Sales", sourceFieldId: fields[1], summarizeBy: "sum"}]}});
    await f.owner.flush();
    const before = session.snapshot(), savedBefore = f.saved(), report = before.workbook.pivotReports()[0];
    const reportCells = (snapshot: ReturnType<WorkbookSession["snapshot"]>) => {
      const bounds = snapshot.workbook.pivotReports()[0].range!;
      const cells = [];
      for (let row = bounds.start.row; row <= bounds.end.row; row++) for (let col = bounds.start.col; col <= bounds.end.col; col++)
        cells.push(snapshot.workbook.cell(sheetId, {row, col}));
      return cells;
    };
    const cellsBefore = reportCells(before);
    expect(cellsBefore).toEqual(expect.arrayContaining([
      expect.objectContaining({value: "East"}), expect.objectContaining({value: "West"}),
      expect.objectContaining({value: {kind: "number", value: 10}}), expect.objectContaining({value: {kind: "number", value: 20}}),
    ]));
    f.fail(true);
    await commit(session, {kind: "range.move", sourceSheetId: sheetId, sourceRange: range(0, 0, 0, 1), targetSheetId: sheetId,
      targetStart: {row: 4, col: 4}, targetPlacement: {kind: "insertCells", shift: "down"}});
    const after = session.snapshot();
    await f.owner.flush();
    expect(f.states.at(-1)).toBe("error"); expect(f.saved()).toBe(savedBefore);
    expect(session.snapshot()).toBe(after);
    expect(after.workbook.document().pivotSources[report.sourceId]).toMatchObject({range: range(5, 4, 7, 5)});
    expect(after.workbook.pivotReports()).toEqual(before.workbook.pivotReports());
    expect(reportCells(after)).toEqual(cellsBefore);
    expect(after.workbook.cell(sheetId, {row: 4, col: 4})?.input).toBe("new-a");
    // Undo while saving is broken must supersede the failed moved snapshot.
    await session.undo(); await f.owner.flush();
    const undone = session.snapshot();
    expect(undone.workbook.document()).toEqual(before.workbook.document());
    expect(reportCells(undone)).toEqual(cellsBefore);
    f.fail(false); f.owner.retry(); await f.owner.flush();
    expect(f.states.at(-1)).toBe("saved"); expect(session.snapshot()).toBe(undone);
    const restored = await f.reopen();
    try {
      expect(restored.session.snapshot().workbook.document()).toEqual(before.workbook.document());
      expect(restored.session.snapshot().workbook.pivotReports()).toEqual(before.workbook.pivotReports());
      expect(reportCells(restored.session.snapshot())).toEqual(cellsBefore);
    } finally {restored.dispose(); await restored.flush();}
    await session.redo(); await f.owner.flush();
    const moved = await f.reopen();
    try {
      expect(moved.session.snapshot().workbook.document()).toEqual(after.workbook.document());
      expect(reportCells(moved.session.snapshot())).toEqual(cellsBefore);
    } finally {moved.dispose(); await moved.flush();}
  } finally {f.owner.dispose(); await f.owner.flush();}
});
