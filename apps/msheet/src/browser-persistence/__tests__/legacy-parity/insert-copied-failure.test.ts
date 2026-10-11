import type {CellCommentThread} from "@msheet/core/types";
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
const COMMENT_PERSON_ID = "11111111-1111-4111-8111-111111111111";
const MENTION_PERSON_ID = "22222222-2222-4222-8222-222222222222";
const SOURCE_ROOT_COMMENT_ID = "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa";
const SOURCE_REPLY_COMMENT_ID = "bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb";
const SOURCE_MENTION_ID = "cccccccc-cccc-4ccc-8ccc-cccccccccccc";

function richCommentThread(): CellCommentThread {
  return {
    persons: [{
      id: COMMENT_PERSON_ID,
      displayName: "Ada",
      userId: "ada@example.test",
    }, {
      id: MENTION_PERSON_ID,
      displayName: "Lin",
      providerId: "Microsoft",
    }],
    comments: [{
      id: SOURCE_ROOT_COMMENT_ID,
      personId: COMMENT_PERSON_ID,
      createdAt: "2026-08-22T10:00:00.000Z",
      text: "Please ask Lin",
      done: true,
      mentions: [{
        id: SOURCE_MENTION_ID,
        personId: MENTION_PERSON_ID,
        startIndex: 11,
        length: 3,
      }],
    }, {
      id: SOURCE_REPLY_COMMENT_ID,
      parentId: SOURCE_ROOT_COMMENT_ID,
      personId: MENTION_PERSON_ID,
      createdAt: "2026-08-22T10:05:00.000Z",
      text: "Reviewed",
    }],
  };
}

// Saving is owned by the host: a failed save retains the completed command and
// retries its immutable document. It does not roll back an already published edit.
it.each(["storage", "serialization"] as const)("recovers copied insertion %s failure with coherent Pivot and comment state", async stage => {
  const f = await fixture(stage, 20, 12), session = f.owner.session;
  const reportCells = (snapshot: ReturnType<WorkbookSession["snapshot"]>) => {
    const bounds = snapshot.workbook.pivotReports()[0].range!, cells = [];
    for (let row = bounds.start.row; row <= bounds.end.row; row++) for (let col = bounds.start.col; col <= bounds.end.col; col++)
      cells.push(snapshot.workbook.cell(sheetId, {row, col}));
    return cells;
  };
  try {
    await commit(session, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "new"}]});
    await commit(session, {kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Review"}, {row: 0, col: 1, input: "new-2"},
        ...[["Region", "Sales"], ["East", "10"], ["West", "20"]].flatMap((row, r) => row.map((input, c) => ({row: r + 4, col: c + 4, input}))) ]},
      {kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, commentThread: richCommentThread()}]},
    ]});
    const fields = ["insert-copy-pivot-source:field:1", "insert-copy-pivot-source:field:2"];
    await commit(session, {kind: "pivot.create", sheetId, name: "Pivot", anchor: {row: 12, col: 0},
      source: {kind: "range", sheetId, range: range(4, 4, 6, 5), refreshPolicy: "onSourceChange", fieldIds: fields},
      definition: {rowFieldIds: [fields[0]], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", caption: "Sum of Sales", sourceFieldId: fields[1], summarizeBy: "sum"}]}});
    await f.owner.flush(); f.backend.save.mockClear();
    const before = session.snapshot(), savedBefore = f.saved(), cellsBefore = reportCells(before), source = before.workbook.captureRange(sheetId, range(0, 0, 0, 1));
    const report = before.workbook.pivotReports()[0];
    expect(cellsBefore).toEqual(expect.arrayContaining([expect.objectContaining({value: "East"}), expect.objectContaining({value: "West"}),
      expect.objectContaining({value: {kind: "number", value: 10}}), expect.objectContaining({value: {kind: "number", value: 20}})]));
    let observed = before.workbook.revision;
    const publications: number[] = [], stop = session.subscribe(snapshot => {
      if (snapshot.workbook.revision !== observed) {observed = snapshot.workbook.revision; publications.push(observed);}
    });
    f.fail(true);
    await commit(session, {kind: "range.paste", source, targetSheetId: sheetId, targetStart: {row: 4, col: 4}, targetPlacement: {kind: "insertCells", shift: "down"}});
    const after = session.snapshot(); await f.owner.flush(); stop();
    expect(publications).toEqual([before.workbook.revision + 1]); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(f.states.at(-1)).toBe("error"); expect(f.onError).toHaveBeenCalledExactlyOnceWith(f.error);
    expect(f.saved()).toBe(savedBefore); expect(session.snapshot()).toBe(after);
    expect(f.backend.save).toHaveBeenCalledTimes(stage === "storage" ? 1 : 0);
    expect(after.workbook.document().pivotSources[report.sourceId]).toMatchObject({range: range(5, 4, 7, 5)});
    expect(after.workbook.pivotReports()).toEqual(before.workbook.pivotReports()); expect(reportCells(after)).toEqual(cellsBefore);
    expect(after.workbook.cell(sheetId, {row: 0, col: 0})?.commentThread).toEqual(richCommentThread());
    expect(after.workbook.cell(sheetId, {row: 4, col: 4})?.input).toBe("Review"); expect(after.workbook.cell(sheetId, {row: 4, col: 5})?.input).toBe("new-2");
    const copied = after.workbook.cell(sheetId, {row: 4, col: 4})?.commentThread;
    expect(copied?.persons).toEqual(richCommentThread().persons);
    expect(copied?.comments.map(comment => comment.id)).toEqual(["00000000-0000-4000-8000-000000000001", "00000000-0000-4000-8000-000000000002"]);
    expect(copied?.comments[0].mentions?.[0].id).toBe("00000000-0000-4000-8000-000000000003");
    expect(copied?.comments[1].parentId).toBe(copied?.comments[0].id);
    f.fail(false); f.backend.save.mockClear(); f.owner.retry(); f.owner.retry(); await f.owner.flush();
    expect(f.states.at(-1)).toBe("saved"); expect(f.backend.save).toHaveBeenCalledTimes(1); expect(session.snapshot()).toBe(after);
    const reloaded = await f.reopen();
    try {expect(reloaded.session.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(reportCells(reloaded.session.snapshot())).toEqual(cellsBefore);}
    finally {reloaded.dispose(); await reloaded.flush();}
    await session.undo(); await f.owner.flush(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(reportCells(session.snapshot())).toEqual(cellsBefore);
    await session.redo(); await f.owner.flush(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(reportCells(session.snapshot())).toEqual(cellsBefore);
  } finally {f.owner.dispose(); await f.owner.flush();}
});

it.each(["down", "right"] as const)("retains and retries the original cross-sheet copied insertion after a %s save failure", async shift => {
  const f = await fixture("storage", 10, 10), session = f.owner.session, sourceSheetId = "sheet-1", target = {row: 3, col: 3};
  try {
    await commit(session, {kind: "cells.write", sheetId: sourceSheetId, writes: [{row: 0, col: 0, input: "persisted copy"}]});
    await session.createSheet("Target"); const targetSheetId = session.snapshot().activeSheetId;
    await commit(session, {kind: "cells.write", sheetId: targetSheetId, writes: [{...target, input: "target"}]});
    session.selectCell(sourceSheetId, {row: 0, col: 0}); expect(session.copySelection()).toMatchObject({status: "copied"});
    session.selectCell(targetSheetId, target); await f.owner.flush(); f.backend.save.mockClear();
    const before = session.snapshot(), savedBefore = f.saved(), capture = session.exportClipboardDocuments();
    const publications: number[] = []; let observed = before.workbook.revision;
    const stop = session.subscribe(snapshot => {
      if (snapshot.workbook.revision !== observed) {observed = snapshot.workbook.revision; publications.push(observed);}
    });
    try {
      f.fail(true); await commit(session, {kind: "session.insertCopiedCells", shift});
      const after = session.snapshot(); await f.owner.flush();
      expect(publications).toEqual([before.workbook.revision + 1]);
      expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
      expect(after.workbook.cell(sourceSheetId, {row: 0, col: 0})?.input).toBe("persisted copy");
      expect(after.workbook.cell(targetSheetId, target)?.input).toBe("persisted copy");
      expect(after.workbook.cell(targetSheetId, shift === "down" ? {row: 4, col: 3} : {row: 3, col: 4})?.input).toBe("target");
      expect(after.clipboard).toBe(before.clipboard); expect(after.clipboardOverlayVisible).toBe(false);
      expect(session.exportClipboardDocuments()).toEqual(capture);
      expect(f.backend.save).toHaveBeenCalledTimes(1); expect(f.saved()).toBe(savedBefore);
      expect(f.states.at(-1)).toBe("error"); expect(f.onError).toHaveBeenCalledExactlyOnceWith(f.error);
      expect(session.snapshot()).toBe(after);
      f.fail(false); f.backend.save.mockClear(); f.owner.retry(); f.owner.retry(); await f.owner.flush();
      expect(f.backend.save).toHaveBeenCalledTimes(1); expect(f.states.at(-1)).toBe("saved");
      expect(session.snapshot()).toBe(after); expect(publications).toEqual([before.workbook.revision + 1]);
      const reopened = await f.reopen();
      try {expect(reopened.session.snapshot().workbook.document()).toEqual(after.workbook.document());}
      finally {reopened.dispose(); await reopened.flush();}
      await session.undo(); await f.owner.flush(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
      await session.redo(); await f.owner.flush(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
      expect(session.snapshot().clipboard).toBe(before.clipboard); expect(session.exportClipboardDocuments()).toEqual(capture);
    } finally {stop();}
  } finally {f.owner.dispose(); await f.owner.flush();}
});
