import { describe, expect, it } from "vitest";
import {
  normalizeCellCommentThread,
  parseNativeWorkbook,
  serializeNativeWorkbook,
  SpreadsheetEngine,
} from "../index";

const ADA_ID = "11111111-1111-4111-8111-111111111111";
const LIN_ID = "22222222-2222-4222-8222-222222222222";
const ROOT_ID = "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa";
const REPLY_ID = "bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb";
const MENTION_ID = "cccccccc-cccc-4ccc-8ccc-cccccccccccc";

function commentThread() {
  return {
    persons: [
      { id: `{${ADA_ID.toUpperCase()}}`, displayName: "Ada", userId: "ada@example.com" },
      { id: LIN_ID, displayName: "Lin", providerId: "Microsoft" },
      { id: "33333333-3333-4333-8333-333333333333", displayName: "Unused" },
    ],
    comments: [{
      id: ROOT_ID,
      personId: ADA_ID,
      createdAt: "2026-08-19T10:00:00Z",
      text: "Please ask Lin",
      done: true,
      mentions: [{
        id: MENTION_ID,
        personId: LIN_ID,
        startIndex: 11,
        length: 3,
      }],
    }, {
      id: REPLY_ID,
      parentId: ROOT_ID,
      personId: LIN_ID,
      createdAt: "2026-08-19T10:05:00+00:00",
      text: "Reviewed",
    }],
  };
}

describe("durable threaded comments", () => {
  it("normalizes identities and timestamps without flattening replies", () => {
    expect(normalizeCellCommentThread(commentThread())).toEqual({
      persons: [
        { id: ADA_ID, displayName: "Ada", userId: "ada@example.com" },
        { id: LIN_ID, displayName: "Lin", providerId: "Microsoft" },
      ],
      comments: [{
        id: ROOT_ID,
        personId: ADA_ID,
        createdAt: "2026-08-19T10:00:00.000Z",
        text: "Please ask Lin",
        done: true,
        mentions: [{ id: MENTION_ID, personId: LIN_ID, startIndex: 11, length: 3 }],
      }, {
        id: REPLY_ID,
        parentId: ROOT_ID,
        personId: LIN_ID,
        createdAt: "2026-08-19T10:05:00.000Z",
        text: "Reviewed",
      }],
    });
  });

  it("rejects missing participants, invalid parent order, and invalid mention ranges", () => {
    expect(normalizeCellCommentThread({
      ...commentThread(),
      comments: [{ ...commentThread().comments[0], personId: LIN_ID.replace(/^2/, "9") }],
    })).toBeUndefined();
    expect(normalizeCellCommentThread({
      ...commentThread(),
      comments: [...commentThread().comments].reverse(),
    })).toBeUndefined();
    expect(normalizeCellCommentThread({
      ...commentThread(),
      comments: [{
        ...commentThread().comments[0],
        mentions: [{ id: MENTION_ID, personId: LIN_ID, startIndex: 99, length: 3 }],
      }],
    })).toBeUndefined();
    expect(normalizeCellCommentThread({
      ...commentThread(),
      comments: [{
        ...commentThread().comments[0],
        createdAt: "2026-02-30T10:00:00Z",
      }],
    })).toBeUndefined();
  });

  it("round-trips through native persistence and moves atomically with its cell", () => {
    const source = new SpreadsheetEngine({ persistence: null });
    const sheetId = source.getState().sheetOrder[0]!;
    source.setCellInput(sheetId, 2, 1, "Review target");
    const state = source.createPersistedState();
    state.sheets[sheetId]!.cells["2,1"]!.commentThread = normalizeCellCommentThread(commentThread());

    const restored = parseNativeWorkbook(serializeNativeWorkbook(state)).state;
    expect(restored.sheets[sheetId]!.cells["2,1"]!.commentThread)
      .toEqual(normalizeCellCommentThread(commentThread()));

    const engine = new SpreadsheetEngine({
      persistence: { load: () => restored, save: () => {} },
    });
    expect(engine.insertRows(sheetId, 0, 1)).toBe(true);
    expect(engine.getCellData(sheetId, 3, 1)?.commentThread)
      .toEqual(normalizeCellCommentThread(commentThread()));
    expect(engine.deleteRows(sheetId, 3, 1)).toBe(true);
    expect(engine.getCellData(sheetId, 3, 1)).toBeUndefined();
  });

  it("rejects invalid native threaded-comment data", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Target");
    const state = engine.createPersistedState();
    state.sheets[sheetId]!.cells["0,0"]!.commentThread = {
      persons: [{ id: ADA_ID, displayName: "Ada" }],
      comments: [{
        id: REPLY_ID,
        parentId: ROOT_ID,
        personId: ADA_ID,
        createdAt: "2026-08-19T10:00:00.000Z",
        text: "Orphan reply",
      }],
    };
    expect(() => serializeNativeWorkbook(state)).toThrowError(/comment thread/i);
  });
});
