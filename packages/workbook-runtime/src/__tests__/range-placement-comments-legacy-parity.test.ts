import {expect, it, vi} from "vitest";
import type {CellCommentThread} from "@msheet/core/types";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand, type WorkbookRangeCopySource} from "../index";
const COMMENT_PERSON_ID = "11111111-1111-4111-8111-111111111111";
const MENTION_PERSON_ID = "22222222-2222-4222-8222-222222222222";
const SOURCE_ROOT_COMMENT_ID = "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa";
const SOURCE_REPLY_COMMENT_ID = "bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb";
const SOURCE_MENTION_ID = "cccccccc-cccc-4ccc-8ccc-cccccccccccc";
const CANONICAL_UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/;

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

function foreignParticipantThread(displayName = "Foreign Ada"): CellCommentThread {
  return {
    persons: [{
      id: COMMENT_PERSON_ID,
      displayName,
      userId: "foreign-ada@example.test",
    }],
    comments: [{
      id: SOURCE_ROOT_COMMENT_ID,
      personId: COMMENT_PERSON_ID,
      createdAt: "2026-08-22T10:00:00.000Z",
      text: "Ask Ada",
      mentions: [{
        id: SOURCE_MENTION_ID,
        personId: COMMENT_PERSON_ID,
        startIndex: 4,
        length: 3,
      }],
    }, {
      id: SOURCE_REPLY_COMMENT_ID,
      parentId: SOURCE_ROOT_COMMENT_ID,
      personId: COMMENT_PERSON_ID,
      createdAt: "2026-08-22T10:05:00.000Z",
      text: "Reviewed",
    }],
  };
}

function residentParticipantThread(displayName: string): CellCommentThread {
  return {
    persons: [{
      id: COMMENT_PERSON_ID,
      displayName,
      userId: displayName === "Foreign Ada"
        ? "foreign-ada@example.test"
        : "resident-ada@example.test",
    }],
    comments: [{
      id: "dddddddd-dddd-4ddd-8ddd-dddddddddddd",
      personId: COMMENT_PERSON_ID,
      createdAt: "2026-08-22T09:00:00.000Z",
      text: "Resident thread",
    }],
  };
}

const origin = {row: 0, col: 0}, target = {row: 4, col: 4}, range = {start: origin, end: origin};
const uuid = (n: number) => `00000000-0000-4000-8000-${String(n).padStart(12, "0")}`;
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result)); return result.commit;
}
async function write(runtime: WorkbookRuntime, sheetId: string, commentThread = richCommentThread(), input = "Review") {
  await commit(runtime, {kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId, writes: [{...origin, input}]},
    {kind: "cells.annotate", sheetId, writes: [{...origin, commentThread}]},
  ]});
}
function thread(runtime: WorkbookRuntime, sheetId: string, cell = origin) {return runtime.snapshot().cell(sheetId, cell)?.commentThread;}
function unique(runtime: WorkbookRuntime) {
  const comments: string[] = [], mentions: string[] = [], people = new Map<string, string>();
  for (const sheet of Object.values(runtime.snapshot().document().sheets)) for (const cell of sheet.cells) {
    const value = cell.data.commentThread;
    for (const person of value?.persons ?? []) {
      const semantics = JSON.stringify({displayName: person.displayName, userId: person.userId ?? null, providerId: person.providerId ?? null});
      expect(people.get(person.id) ?? semantics).toBe(semantics); people.set(person.id, semantics);
    }
    for (const comment of value?.comments ?? []) {comments.push(comment.id); mentions.push(...(comment.mentions ?? []).map(mention => mention.id));}
  }
  expect(new Set(comments).size).toBe(comments.length); expect(new Set(mentions).size).toBe(mentions.length);
  expect(comments.every(id => CANONICAL_UUID.test(id))).toBe(true); expect(mentions.every(id => CANONICAL_UUID.test(id))).toBe(true);
  expect(new Set([...people.keys(), ...comments, ...mentions]).size).toBe(people.size + comments.length + mentions.length);
}
async function place(runtime: WorkbookRuntime, source: WorkbookRangeCopySource, sheetId: string, start = target, shift: "down" | "right" = "down") {
  const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
  const result = await commit(runtime, {kind: "range.paste", source, targetSheetId: sheetId, targetStart: start, targetPlacement: {kind: "insertCells", shift}});
  stop(); expect(notify).toHaveBeenCalledTimes(1);
  const after = runtime.snapshot().document();
  await runtime.restore(result.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(result.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
  expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
  if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();}
}
it.each(["same", "cross"] as const)("rebases copied threaded-comment and mention identities for a %s-sheet placement", async scope => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 12}, () => {}), id = "sheet-1", destination = scope === "same" ? id : "sheet-2";
  try {
    await commit(runtime, {kind: "sheet.rename", sheetId: id, name: "Origin"});
    if (scope === "cross") await commit(runtime, {kind: "sheet.create", name: "Target"});
    await write(runtime, id); const before = thread(runtime, id), source = runtime.snapshot().captureRange(id, range);
    await place(runtime, source, destination);
    const placed = thread(runtime, destination, target);
    expect(thread(runtime, id)).toEqual(before); expect(placed?.persons).toEqual(before?.persons); expect(placed?.comments).toHaveLength(2);
    expect(placed?.comments[0]).toMatchObject({personId: COMMENT_PERSON_ID, createdAt: "2026-08-22T10:00:00.000Z", text: "Please ask Lin", done: true,
      mentions: [expect.objectContaining({personId: MENTION_PERSON_ID, startIndex: 11, length: 3})]});
    expect(placed?.comments[1]).toMatchObject({parentId: placed?.comments[0].id, personId: MENTION_PERSON_ID, createdAt: "2026-08-22T10:05:00.000Z", text: "Reviewed"});
    expect(placed?.comments.map(comment => comment.id)).not.toContain(SOURCE_ROOT_COMMENT_ID);
    expect(placed?.comments.map(comment => comment.id)).not.toContain(SOURCE_REPLY_COMMENT_ID);
    expect(placed?.comments[0].mentions?.[0].id).not.toBe(SOURCE_MENTION_ID); unique(runtime);
  } finally {runtime.dispose();}
});
it("allocates deterministic batch-wide identities for repeated detached placements", async () => {
  const runtime = createWorkbookRuntime({rows: 14, cols: 14}, () => {}), id = "sheet-1";
  try {
    await commit(runtime, {kind: "sheet.rename", sheetId: id, name: "Origin"}); await write(runtime, id);
    const first = runtime.snapshot().captureRange(id, range), second = runtime.snapshot().captureRange(id, range);
    await place(runtime, first, id); await place(runtime, second, id, {row: 8, col: 8}, "right");
    for (const [cell, n] of [[target, 1], [{row: 8, col: 8}, 4]] as const) {
      const placed = thread(runtime, id, cell);
      expect(placed?.comments.map(comment => comment.id)).toEqual([uuid(n), uuid(n + 1)]);
      expect(placed?.comments[0].mentions?.[0].id).toBe(uuid(n + 2));
    }
    expect(thread(runtime, id)).toEqual(richCommentThread()); unique(runtime);
    // Reuse both captured capabilities after the original source is removed.
    await commit(runtime, {kind: "cells.annotate", sheetId: id, writes: [{...origin, commentThread: null}]});
    await place(runtime, first, id, {row: 10, col: 0}); await place(runtime, second, id, {row: 11, col: 2});
    expect(thread(runtime, id, {row: 10, col: 0})?.persons).toEqual(richCommentThread().persons);
    expect(thread(runtime, id, {row: 11, col: 2})?.comments.map(comment => comment.text)).toEqual(["Please ask Lin", "Reviewed"]); unique(runtime);
  } finally {runtime.dispose();}
});
it("rebases a foreign participant UUID when resident metadata conflicts", async () => {
  await foreignCase(false);
});
it("reuses a foreign participant UUID when resident metadata is identical", async () => {
  await foreignCase(true);
});
async function foreignCase(identical: boolean) {
  const runtime = createWorkbookRuntime({rows: 12, cols: 12}, () => {}), foreign = createWorkbookRuntime({rows: 12, cols: 12}, () => {}), id = "sheet-1";
  try {
    const resident = residentParticipantThread(identical ? "Foreign Ada" : "Resident Ada"), incoming = foreignParticipantThread();
    await write(runtime, id, resident); await commit(foreign, {kind: "sheet.rename", sheetId: id, name: "Foreign Origin"}); await write(foreign, id, incoming, "Foreign review");
    const before = runtime.snapshot(), untouched = foreign.snapshot(), source = foreign.snapshot().captureRange(id, range);
    await place(runtime, source, id);
    const placed = thread(runtime, id, target), personId = identical ? COMMENT_PERSON_ID : uuid(1);
    expect(thread(runtime, id)).toEqual(resident); expect(before.cell(id, origin)?.commentThread).toEqual(resident);
    expect(foreign.snapshot()).toBe(untouched); expect(thread(foreign, id)).toEqual(incoming);
    expect(placed?.persons).toEqual([{id: personId, displayName: "Foreign Ada", userId: "foreign-ada@example.test"}]);
    expect(placed?.comments.map(comment => comment.personId)).toEqual([personId, personId]);
    expect(placed?.comments[0].mentions?.[0].personId).toBe(personId);
    expect(placed?.comments[1].parentId).toBe(placed?.comments[0].id);
    if (identical) {
      expect(placed?.comments.map(comment => comment.id)).toEqual([uuid(1), uuid(2)]); expect(placed?.comments[0].mentions?.[0].id).toBe(uuid(3));
    } else expect(personId).not.toBe(COMMENT_PERSON_ID);
    unique(runtime);
  } finally {runtime.dispose(); foreign.dispose();}
}
