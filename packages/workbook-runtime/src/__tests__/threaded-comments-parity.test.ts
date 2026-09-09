import {expect, it} from "vitest";
import {normalizeCellCommentThread} from "@msheet/core/threaded-comments";
import type {CellCommentThread} from "@msheet/core/types";
import {createWorkbookRuntime, loadWorkbookRuntime, type SingleWorkbookCommand} from "../index";

const ada = "11111111-1111-4111-8111-111111111111", lin = "22222222-2222-4222-8222-222222222222";
const root = "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa", reply = "bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb";
const mention = "cccccccc-cccc-4ccc-8ccc-cccccccccccc", sheetId = "sheet-1";
function source(): CellCommentThread {
  return {persons: [
    {id: `{${ada.toUpperCase()}}`, displayName: "Ada", userId: "ada@example.com"},
    {id: lin, displayName: "Lin", providerId: "Microsoft"},
    {id: "33333333-3333-4333-8333-333333333333", displayName: "Unused"},
  ], comments: [
    {id: root, personId: ada, createdAt: "2026-08-19T10:00:00Z", text: "Please ask Lin", done: true,
      mentions: [{id: mention, personId: lin, startIndex: 11, length: 3}]},
    {id: reply, parentId: root, personId: lin, createdAt: "2026-08-19T10:05:00+00:00", text: "Reviewed"},
  ]};
}
function expected(): CellCommentThread {
  return {persons: [
    {id: ada, displayName: "Ada", userId: "ada@example.com"},
    {id: lin, displayName: "Lin", providerId: "Microsoft"},
  ], comments: [
    {id: root, personId: ada, createdAt: "2026-08-19T10:00:00.000Z", text: "Please ask Lin", done: true,
      mentions: [{id: mention, personId: lin, startIndex: 11, length: 3}]},
    {id: reply, parentId: root, personId: lin, createdAt: "2026-08-19T10:05:00.000Z", text: "Reviewed"},
  ]};
}
const annotate = (commentThread: CellCommentThread): SingleWorkbookCommand => ({kind: "cells.annotate", sheetId, writes: [{row: 2, col: 1, commentThread}]});

it("normalizes shared comment identities and timestamps and preserves replies and mentions through public annotation", async () => {
  const normalized = normalizeCellCommentThread(source());
  expect(normalized).toEqual(expected());
  if (!normalized) throw new Error("Expected normalized thread");
  const runtime = createWorkbookRuntime({rows: 10, cols: 5}, () => {});
  try {
    const pending = runtime.execute(annotate(normalized));
    normalized.comments[0].text = "Caller mutation";
    expect((await pending).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 1})?.commentThread).toEqual(expected());
  } finally {runtime.dispose();}
});

it("rejects missing participants, reversed parents, invalid mentions and impossible dates without publication", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 5}, () => {});
  try {
    const before = runtime.snapshot();
    let publications = 0;
    runtime.subscribe(() => publications++);
    const changes: ((thread: CellCommentThread) => void)[] = [
      thread => {thread.comments[0].personId = lin.replace(/^2/, "9");},
      thread => {thread.comments.reverse();},
      thread => {thread.comments[0].mentions![0].startIndex = 99;},
      thread => {thread.comments[0].createdAt = "2026-02-30T10:00:00.000Z";},
    ];
    for (const change of changes) {
      const thread = expected(); change(thread);
      expect(normalizeCellCommentThread(thread)).toBeUndefined();
      expect((await runtime.execute(annotate(thread))).status).toBe("rejected");
      expect(runtime.snapshot()).toBe(before);
    }
    expect(publications).toBe(0);
    expect((await runtime.execute(annotate(expected()))).status).toBe("committed");
    expect(publications).toBe(1);
  } finally {runtime.dispose();}
});

it("round-trips a complete thread and moves or deletes it atomically with its owning cell", async () => {
  const sourceRuntime = createWorkbookRuntime({rows: 10, cols: 5}, () => {});
  expect((await sourceRuntime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "Review target"}]}, annotate(expected()),
  ]})).status).toBe("committed");
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(sourceRuntime.snapshot().document())), {}, () => {});
  sourceRuntime.dispose();
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  const runtime = loaded.runtime;
  try {
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 1})).toMatchObject({input: "Review target", commentThread: expected()});
    for (const command of [
      {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1},
      {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 3, count: 1},
    ] as const) {
      const before = runtime.snapshot().document();
      const publications: ReturnType<typeof runtime.snapshot>[] = [];
      const stop = runtime.subscribe(commit => {publications.push(commit.after);});
      const result = await runtime.execute(command); stop();
      expect(result.status).toBe("committed");
      if (result.status !== "committed") throw new Error("Expected structural commit");
      expect(publications).toEqual([runtime.snapshot()]);
      if (command.operation === "insert") {
        expect(runtime.snapshot().cell(sheetId, {row: 2, col: 1})).toBeUndefined();
        expect(runtime.snapshot().cell(sheetId, {row: 3, col: 1})?.commentThread).toEqual(expected());
      } else expect(runtime.snapshot().cell(sheetId, {row: 3, col: 1})).toBeUndefined();
      const after = runtime.snapshot().document();
      await runtime.restore(result.commit.history, "undo");
      expect(runtime.snapshot().document()).toEqual(before);
      await runtime.restore(result.commit.history, "redo");
      expect(runtime.snapshot().document()).toEqual(after);
      const reloaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
      expect(reloaded.status).toBe("loaded");
      if (reloaded.status === "loaded") {
        expect(reloaded.runtime.snapshot().document()).toEqual(after);
        reloaded.runtime.dispose();
      }
    }
  } finally {runtime.dispose();}
});
