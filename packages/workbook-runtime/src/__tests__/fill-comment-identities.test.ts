import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", id = (n: number) => `00000000-0000-4000-8000-${n.toString(16).padStart(12, "0")}`;
const thread = {persons: [{id: id(100), displayName: "Ada"}, {id: id(101), displayName: "Lin"}], comments: [
  {id: id(110), personId: id(100), text: "Ask Lin", createdAt: "2026-08-22T10:00:00.000Z", done: true, mentions: [{id: id(112), personId: id(101), startIndex: 4, length: 3}]},
  {id: id(111), personId: id(101), parentId: id(110), text: "Reviewed", createdAt: "2026-08-22T10:05:00.000Z"},
]};
const range = {start: {row: 0, col: 0}, end: {row: 3, col: 0}};
it.each(["fill", "autofill"] as const)("gives each %s copy distinct comment and mention identities while preserving relationships", async mode => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 5}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Review"}]});
    await runtime.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, commentThread: thread}]});
    const before = runtime.snapshot();
    const command: WorkbookCommand = mode === "fill" ? {kind: "range.fill", sheetId, range, options: {kind: "copy", direction: "down"}}
      : {kind: "range.autofill", sheetId, source: {start: range.start, end: range.start}, target: range.end};
    const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    const used = new Set([id(110), id(111), id(112)]);
    for (let row = 1; row <= 3; row++) {
      const copied = runtime.snapshot().cell(sheetId, {row, col: 0})?.commentThread!;
      expect(copied).toBeDefined(); expect(copied.persons).toEqual(thread.persons);
      expect(copied.comments[1].parentId).toBe(copied.comments[0].id);
      for (const [i, comment] of copied.comments.entries()) {
        expect(comment).toMatchObject({text: thread.comments[i].text, personId: thread.comments[i].personId, createdAt: thread.comments[i].createdAt});
        expect(used.has(comment.id)).toBe(false); used.add(comment.id);
        for (const mention of comment.mentions ?? []) {expect(used.has(mention.id)).toBe(false); used.add(mention.id); expect(mention).toMatchObject({personId: id(101), startIndex: 4, length: 3});}
      }
      expect(copied.comments[0].done).toBe(true);
    }
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.commentThread).toEqual(thread);
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {}); expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
it.each(["series", "autofill"] as const)("preserves destination thread identities for numeric %s", async mode => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 5}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "1"}, {row: 1, col: 0, input: "2"}, {row: 2, col: 0, input: "99"}]});
    await runtime.execute({kind: "cells.annotate", sheetId, writes: [{row: 2, col: 0, commentThread: thread}]});
    const before = runtime.snapshot().cell(sheetId, {row: 2, col: 0})?.commentThread;
    const command: WorkbookCommand = mode === "series" ? {kind: "range.fill", sheetId, range, options: {kind: "series", direction: "down", seriesType: "number", step: 1}}
      : {kind: "range.autofill", sheetId, source: {start: range.start, end: {row: 1, col: 0}}, target: range.end};
    expect((await runtime.execute(command)).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})?.value).toEqual({kind: "number", value: 3});
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})?.commentThread).toEqual(before);
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 0})?.commentThread).toBeUndefined();
  } finally {runtime.dispose();}
});
it("reserves other-sheet identities and discards provisional comment copies when a later batch command rejects", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 5}, () => {});
  try {
    await runtime.execute({kind: "sheet.create", name: "Other"});
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Review"}]});
    await runtime.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, commentThread: thread}]});
    const resident = {persons: thread.persons, comments: [{id: id(1), personId: id(100), text: "Other", createdAt: "2026-08-22T10:00:00.000Z"}]};
    await runtime.execute({kind: "cells.annotate", sheetId: "sheet-2", writes: [{row: 0, col: 0, commentThread: resident}]});
    const before = runtime.snapshot(), command = {kind: "range.fill" as const, sheetId, range, options: {kind: "copy" as const, direction: "down" as const}};
    expect((await runtime.execute({kind: "workbook.batch", commands: [command, {kind: "sheet.delete", sheetId: "missing"}]})).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(before);
    expect((await runtime.execute(command)).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.commentThread?.comments[0].id).toBe(id(2));
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.commentThread).toEqual(resident);
  } finally {runtime.dispose();}
});
it("gives duplicated sheets independent threaded comments across repeated copies and exact history", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 5}, () => {});
  try {
    await runtime.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, commentThread: thread}]});
    const seen = new Set([id(110), id(111), id(112)]);
    for (const copiedSheet of ["sheet-2", "sheet-3"]) {
      const before = runtime.snapshot(), outcome = await runtime.execute({kind: "sheet.duplicate", sheetId, beforeSheetId: null});
      expect(outcome.status).toBe("committed"); if (outcome.status !== "committed") throw Error(JSON.stringify(outcome));
      const copy = runtime.snapshot().cell(copiedSheet, {row: 0, col: 0})?.commentThread!;
      expect(copy.persons).toEqual(thread.persons); expect(copy.comments[1].parentId).toBe(copy.comments[0].id);
      for (const [i, comment] of copy.comments.entries()) {
        expect(comment).toMatchObject({text: thread.comments[i].text, personId: thread.comments[i].personId, createdAt: thread.comments[i].createdAt});
        expect(seen.has(comment.id)).toBe(false); seen.add(comment.id);
        for (const mention of comment.mentions ?? []) {expect(seen.has(mention.id)).toBe(false); seen.add(mention.id); expect(mention).toMatchObject({personId: id(101), startIndex: 4, length: 3});}
      }
      const after = runtime.snapshot().document();
      await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
      await runtime.restore(outcome.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
      const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {}); expect(loaded.status).toBe("loaded");
      if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();}
      expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.commentThread).toEqual(thread);
    }
  } finally {runtime.dispose();}
});
