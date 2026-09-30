import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import type {CellCommentThread} from "@msheet/core/types";
import {exportWorkbookRangeDocument, importWorkbookRangeDocument, type WorkbookRangeCopySource} from "@msheet/workbook-runtime";
import {createWorkbookSession} from "../runtime";
const create = () => createWorkbookSession({rows: 12, cols: 12}, error => {throw error;});
const id = "sheet-1", a1 = {row: 0, col: 0}, e5 = {row: 4, col: 4};
const insert = (s: ReturnType<typeof create>, source: WorkbookRangeCopySource) => s.execute({kind: "range.paste", source, targetSheetId: id, targetStart: e5, targetPlacement: {kind: "insertCells", shift: "down"}});
async function history(s: ReturnType<typeof create>, before: ReturnType<ReturnType<typeof create>["snapshot"]>) {
  const after = s.snapshot(); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
}
const FOREIGN_PARTICIPANT_ID = "71111111-1111-4111-8111-111111111111";
const FOREIGN_ROOT_COMMENT_ID = "72222222-2222-4222-8222-222222222222";
const FOREIGN_REPLY_COMMENT_ID = "73333333-3333-4333-8333-333333333333";
const FOREIGN_MENTION_ID = "74444444-4444-4444-8444-444444444444";

function foreignParticipantThread(): CellCommentThread {
  return {
    persons: [{
      id: FOREIGN_PARTICIPANT_ID,
      displayName: "Foreign Ada",
      userId: "foreign-ada@example.test",
    }],
    comments: [{
      id: FOREIGN_ROOT_COMMENT_ID,
      personId: FOREIGN_PARTICIPANT_ID,
      createdAt: "2026-08-22T10:00:00.000Z",
      text: "Ask Ada",
      mentions: [{
        id: FOREIGN_MENTION_ID,
        personId: FOREIGN_PARTICIPANT_ID,
        startIndex: 4,
        length: 3,
      }],
    }, {
      id: FOREIGN_REPLY_COMMENT_ID,
      parentId: FOREIGN_ROOT_COMMENT_ID,
      personId: FOREIGN_PARTICIPANT_ID,
      createdAt: "2026-08-22T10:05:00.000Z",
      text: "Reviewed",
    }],
  };
}

function residentParticipantThread(identical: boolean): CellCommentThread {
  return {
    persons: [{
      id: FOREIGN_PARTICIPANT_ID,
      displayName: identical ? "Foreign Ada" : "Resident Ada",
      userId: identical
        ? "foreign-ada@example.test"
        : "resident-ada@example.test",
    }],
    comments: [{
      id: "75555555-5555-4555-8555-555555555555",
      personId: FOREIGN_PARTICIPANT_ID,
      createdAt: "2026-08-22T09:00:00.000Z",
      text: "Resident thread",
    }],
  };
}
it.each([true, false])("keeps a foreign colliding insertion source detached with identity provenance %s", async includeIdentity => {
  const foreign = create(), s = create();
  try {
    await foreign.execute({kind: "sheet.rename", sheetId: id, name: "Shared Origin"});
    await foreign.execute({kind: "cells.write", sheetId: id, writes: [{...a1, input: "='Shared Origin'!E5"}]});
    const capture = foreign.snapshot().workbook.captureRange(id, {start: a1, end: a1});
    const exported = exportWorkbookRangeDocument(capture);
    const source = includeIdentity ? capture : importWorkbookRangeDocument(JSON.parse(JSON.stringify(exported)));
    await s.execute({kind: "sheet.rename", sheetId: id, name: "Shared Origin"});
    await s.execute({kind: "sheet.rename", sheetId: id, name: "Local Alias"});
    await s.execute({kind: "cells.write", sheetId: id, writes: [{...e5, input: "LANE"}]});
    s.goTo("E5"); const before = s.snapshot(), foreignBefore = foreign.snapshot().workbook.document();
    expect(await insert(s, source)).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(id, e5)?.input).toBe("='Shared Origin'!I9");
    expect(s.snapshot().workbook.cell(id, {row: 5, col: 4})?.input).toBe("LANE");
    expect(foreign.snapshot().workbook.document()).toEqual(foreignBefore);
    expect(exportWorkbookRangeDocument(source)).toEqual(exported); await history(s, before);
  } finally {s.dispose(); foreign.dispose();}
});
it.each([false, true])("preserves foreign participant identity on insertion (identical resident: %s)", async identical => {
  const foreign = create(), s = create();
  const foreignThread = foreignParticipantThread(), residentThread = residentParticipantThread(identical);
  try {
    for (const [host, input, commentThread] of [[foreign, "Foreign threaded cell", foreignThread], [s, "Resident threaded cell", residentThread]] as const) {
      expect(await host.execute({kind: "cells.write", sheetId: id, writes: [{...a1, input}]})).toMatchObject({status: "committed"});
      expect(await host.execute({kind: "cells.annotate", sheetId: id, writes: [{...a1, commentThread}]})).toMatchObject({status: "committed"});
    }
    const capture = foreign.snapshot().workbook.captureRange(id, {start: a1, end: a1}), exported = exportWorkbookRangeDocument(capture);
    const source = importWorkbookRangeDocument(JSON.parse(JSON.stringify(exported)));
    s.goTo("E5"); const before = s.snapshot();
    expect(await insert(s, source)).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(id, a1)?.commentThread).toEqual(residentThread);
    expect(foreign.snapshot().workbook.cell(id, a1)?.commentThread).toEqual(foreignThread);
    const placed = s.snapshot().workbook.cell(id, e5)?.commentThread, personId = placed?.persons[0]?.id;
    expect(personId).toBeDefined();
    if (identical) {expect(personId).toBe(FOREIGN_PARTICIPANT_ID); expect(placed?.persons).toEqual(foreignThread.persons);}
    else {expect(personId).not.toBe(FOREIGN_PARTICIPANT_ID); expect(placed?.persons[0]).toEqual({...foreignThread.persons[0], id: personId});}
    expect(placed?.comments.map(comment => comment.personId)).toEqual([personId, personId]);
    expect(placed?.comments[0].mentions?.[0].personId).toBe(personId);
    expect(placed?.comments[1].parentId).toBe(placed?.comments[0].id);
    expect(placed?.comments[0].id).not.toBe(FOREIGN_ROOT_COMMENT_ID);
    expect(placed?.comments[1].id).not.toBe(FOREIGN_REPLY_COMMENT_ID);
    expect(exportWorkbookRangeDocument(source)).toEqual(exported); await history(s, before);
  } finally {s.dispose(); foreign.dispose();}
});
