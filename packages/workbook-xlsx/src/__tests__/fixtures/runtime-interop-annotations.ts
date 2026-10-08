import {createWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import type {CellCommentThread} from "@msheet/core/types";
import {serializeRuntimeXlsxWorkbook} from "../../runtime";

export const INTEROP_COMMENT_THREAD: CellCommentThread = {
    persons: [{
      id: "11111111-1111-4111-8111-111111111111",
      displayName: "Ada Lovelace",
      userId: "ada@example.com",
    }, {
      id: "22222222-2222-4222-8222-222222222222",
      displayName: "Grace Hopper",
      providerId: "Microsoft",
    }],
    comments: [{
      id: "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa",
      personId: "11111111-1111-4111-8111-111111111111",
      createdAt: "2026-08-19T10:00:00.000Z",
      text: "Ask Grace",
      done: true,
      mentions: [{
        id: "cccccccc-cccc-4ccc-8ccc-cccccccccccc",
        personId: "22222222-2222-4222-8222-222222222222",
        startIndex: 4,
        length: 5,
      }],
    }, {
      id: "bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb",
      parentId: "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa",
      personId: "22222222-2222-4222-8222-222222222222",
      createdAt: "2026-08-19T10:05:00.000Z",
      text: "Reviewed",
    }],
  };

/** Author the original external-consumer annotation fixtures with current commands. */
export async function createInteropAnnotationWorkbook(kind: "notes" | "threaded-comments") {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  const sheetId = "sheet-1";
  async function commit(command: WorkbookCommand) {
    const result = await runtime.execute(command);
    if (result.status !== "committed") throw Error(JSON.stringify(result));
  }
  try {
    await commit({kind: "sheet.rename", sheetId, name: kind === "notes" ? "Notes" : "Threaded Review"});
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Reviewed value"}]});
    await commit({kind: "cells.annotate", sheetId, writes: kind === "notes" ? [
      {row: 0, col: 0, note: {author: "Ada Lovelace", text: "First line\nSecond line — preserved"}},
      {row: 3, col: 2, note: {author: "Grace Hopper", text: "Note on an empty cell"}},
    ] : [{row: 0, col: 0, commentThread: INTEROP_COMMENT_THREAD}]});
    const before = runtime.snapshot(), document = before.document();
    const exported = await serializeRuntimeXlsxWorkbook(document);
    if (runtime.snapshot() !== before || JSON.stringify(runtime.snapshot().document()) !== JSON.stringify(document)) throw Error("Export mutated its source");
    return exported;
  } finally {runtime.dispose();}
}
