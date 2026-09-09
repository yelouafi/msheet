import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1";
const move = {kind: "range.move", sourceSheetId: sheetId, targetSheetId: sheetId,
  sourceRange: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, targetStart: {row: 2, col: 2}} as const;
it.each(["input", "format"] as const)("rejects an unsupported %s destination write without moving the source", async kind => {
  const runtime = createWorkbookRuntime({rows: 6, cols: 6}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "source"}]})).status).toBe("committed");
    const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    try {
      const targetWrite = kind === "input" ? {kind, sheetId, row: 2, col: 2, input: "replacement"} : {kind, sheetId, row: 2, col: 2};
      expect(await runtime.execute({...move, targetWrites: [targetWrite]} as unknown as WorkbookCommand))
        .toMatchObject({status: "rejected", code: "invalidRangeMove"});
      expect(runtime.snapshot()).toBe(before); expect(notify).not.toHaveBeenCalled();
    } finally {stop();}
  } finally {runtime.dispose();}
});

function emptyMetadataPlan() {return {borderPatches: [], conditionalFormats: [], dataValidationRules: [], targetCoords: [], targetRanges: []};}
function validCommentThread() {
  const personId = "11111111-1111-4111-8111-111111111111";
  return {
    persons: [{ id: personId, displayName: "Ada" }],
    comments: [{
      id: "22222222-2222-4222-8222-222222222222",
      personId,
      createdAt: "2026-08-22T10:00:00.000Z",
      text: "Review",
      mentions: [{
        id: "33333333-3333-4333-8333-333333333333",
        personId,
        startIndex: 0,
        length: 3,
      }],
    }],
  };
}

function withTransferWrite(
  base: typeof move,
  payload: unknown,
  extras: Record<string, unknown> = {},
): unknown {
  return {
    ...base,
    targetWrites: [{
      kind: "transfer",
      sheetId: base.targetSheetId,
      row: base.targetStart.row,
      col: base.targetStart.col,
      payload,
      ...extras,
    }],
  };
}


it.each([
    ["null input", () => null, "invalidMoveInput"],
    ["revoked outer proxy", (base: typeof move) => {
      const hostile = Proxy.revocable(base, {});
      hostile.revoke();
      return hostile.proxy;
    }, "invalidMoveInput"],
    ["null source range", (base: typeof move) => ({
      ...base,
      sourceRange: null,
    }), "invalidSourceRange"],
    ["null destination writes", (base: typeof move) => ({
      ...base,
      targetWrites: null,
    }), "invalidTargetWrite"],
    ["null metadata", (base: typeof move) => ({
      ...base,
      targetMetadataPlan: null,
    }), "invalidTargetMetadata"],
    ["malformed nested metadata range", (base: typeof move) => ({
      ...base,
      targetMetadataPlan: {
        ...emptyMetadataPlan(),
        conditionalFormats: [{
          id: "bad-cf",
          priority: 0,
          ranges: null,
          condition: { type: "formula", formula: "=TRUE" },
          format: { bold: true },
        }],
      },
    }), "invalidTargetMetadata"],
    ["null nested transfer payload", (base: typeof move) => ({
      ...base,
      targetWrites: [{
        kind: "transfer",
        sheetId: base.targetSheetId,
        row: base.targetStart.row,
        col: base.targetStart.col,
        payload: null,
      }],
    }), "invalidTargetWrite"],
    ["malformed nested transfer hyperlink", (base: typeof move) => ({
      ...base,
      targetWrites: [{
        kind: "transfer",
        sheetId: base.targetSheetId,
        row: base.targetStart.row,
        col: base.targetStart.col,
        payload: {
          input: "source",
          hyperlink: {
            kind: "range",
            sheetId: base.sourceSheetId,
            range: null,
          },
        },
      }],
    }), "invalidTargetWrite"],
    ["non-boolean transfer format flag", (base: typeof move) => (
      withTransferWrite(base, { input: "source", format: { bold: "yes" } })
    ), "invalidTargetWrite"],
    ["invalid transfer format union", (base: typeof move) => (
      withTransferWrite(base, { input: "source", format: { align: "diagonal" } })
    ), "invalidTargetWrite"],
    ["malformed nested transfer data bar", (base: typeof move) => (
      withTransferWrite(base, {
        input: "source",
        format: {
          dataBar: {
            color: "#123456",
            ratio: Number.NaN,
            axisRatio: 0.5,
            axisColor: "#000000",
            direction: "positive",
            showValue: true,
          },
        },
      })
    ), "invalidTargetWrite"],
    ["malformed nested transfer icon set", (base: typeof move) => (
      withTransferWrite(base, {
        input: "source",
        format: { iconSet: { iconSet: "3Arrows", iconIndex: 4, showValue: true } },
      })
    ), "invalidTargetWrite"],
    ["malformed transfer note", (base: typeof move) => (
      withTransferWrite(base, { input: "source", note: { author: 42, text: "Review" } })
    ), "invalidTargetWrite"],
    ["string-array transfer comment thread", (base: typeof move) => (
      withTransferWrite(base, {
        input: "source",
        commentThread: { persons: ["bad-person"], comments: ["bad-comment"] },
      })
    ), "invalidTargetWrite"],
    ["malformed transfer comment person", (base: typeof move) => {
      const commentThread = validCommentThread();
      commentThread.persons[0]!.displayName = "";
      return withTransferWrite(base, { input: "source", commentThread });
    }, "invalidTargetWrite"],
    ["malformed transfer comment timestamp", (base: typeof move) => {
      const commentThread = validCommentThread();
      commentThread.comments[0]!.createdAt = "not-a-time";
      return withTransferWrite(base, { input: "source", commentThread });
    }, "invalidTargetWrite"],
    ["malformed transfer comment status", (base: typeof move) => {
      const commentThread = validCommentThread();
      return withTransferWrite(base, {
        input: "source",
        commentThread: {
          ...commentThread,
          comments: [{ ...commentThread.comments[0], done: "yes" }],
        },
      });
    }, "invalidTargetWrite"],
    ["malformed transfer comment mention", (base: typeof move) => {
      const commentThread = validCommentThread();
      commentThread.comments[0]!.mentions[0]!.startIndex = -1;
      return withTransferWrite(base, { input: "source", commentThread });
    }, "invalidTargetWrite"],
    ["non-finite transfer materialization", (base: typeof move) => (
      withTransferWrite(
        base,
        { input: "source" },
        { materialization: { value: { kind: "number", value: Number.NaN } } },
      )
    ), "invalidTargetWrite"],
    ["formula transfer materialization source", (base: typeof move) => (
      withTransferWrite(
        base,
        { input: "source" },
        { materialization: { value: "source", source: { kind: "formula" } } },
      )
    ), "invalidTargetWrite"],
    ["unexpected transfer payload field", (base: typeof move) => (
      withTransferWrite(base, {
        input: "source",
        spill: { kind: "anchor", width: 1, height: 1 },
      })
    ), "invalidTargetWrite"],
    ["throwing transfer payload getter", (base: typeof move) => (
      withTransferWrite(base, Object.defineProperty({}, "input", {
        enumerable: true,
        get: () => { throw new Error("hostile getter"); },
      }))
    ), "invalidTargetWrite"],
    ["malformed delete destination", (base: typeof move) => ({
      ...base,
      targetWrites: [{
        kind: "delete",
        row: base.targetStart.row,
        col: base.targetStart.col,
      }],
    }), "invalidTargetWrite"],
    ["malformed nested metadata condition", (base: typeof move) => ({
      ...base,
      targetMetadataPlan: {
        ...emptyMetadataPlan(),
        conditionalFormats: [{
          id: "bad-cf",
          priority: 0,
          ranges: [{ start: base.targetStart, end: base.targetStart }],
          condition: {},
          format: { bold: true },
        }],
      },
    }), "invalidTargetMetadata"],
  ] as const)("rejects malformed move input: %s", async (label, createMalformed, _legacyCode) => {
  const runtime = createWorkbookRuntime({rows: 6, cols: 6}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "source"}]})).status).toBe("committed");
    const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    try {
      const malformed = createMalformed(move) as unknown as WorkbookCommand;
      const pending = runtime.execute(malformed);
      if (["revoked outer proxy", "throwing transfer payload getter"].includes(label))
        await expect(pending).rejects.toBeInstanceOf(TypeError);
      else if (label === "null input") expect(await pending).toMatchObject({status: "rejected", code: "invalidCommand"});
      else expect(await pending).toMatchObject({status: "rejected", code: "invalidRangeMove"});
      expect(runtime.snapshot()).toBe(before); expect(runtime.snapshot().document()).toEqual(before.document());
      expect(notify).not.toHaveBeenCalled();
    } finally {stop();}
  } finally {runtime.dispose();}
});

it("derives complete unique destination coverage and rejects partial or duplicate caller writes", async () => {
  const runtime = createWorkbookRuntime({rows: 6, cols: 6}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "a"}, {row: 0, col: 1, input: "b"}]})).status).toBe("committed");
    const command = {...move, sourceRange: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}};
    const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    const oneWrite = {kind: "delete", sheetId, row: 2, col: 2};
    try {
      for (const targetWrites of [[oneWrite], [oneWrite, oneWrite]]) {
        expect(await runtime.execute({...command, targetWrites} as unknown as WorkbookCommand)).toMatchObject({status: "rejected", code: "invalidRangeMove"});
        expect(runtime.snapshot()).toBe(before); expect(notify).not.toHaveBeenCalled();
      }
      expect((await runtime.execute(command)).status).toBe("committed");
      expect(runtime.snapshot().cell(sheetId, {row: 2, col: 2})?.input).toBe("a");
      expect(runtime.snapshot().cell(sheetId, {row: 2, col: 3})?.input).toBe("b");
      expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toBeUndefined();
      expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})).toBeUndefined();
      expect(notify).toHaveBeenCalledTimes(1);
    } finally {stop();}
  } finally {runtime.dispose();}
});
