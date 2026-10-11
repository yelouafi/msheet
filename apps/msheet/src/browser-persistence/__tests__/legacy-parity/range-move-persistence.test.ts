import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import type {WorkbookSessionCommand} from "@msheet/session/runtime";
import {openPersistedWorkbookSession, type WorkbookPersistenceState} from "../../workbook-session-persistence";
const sheetId = "sheet-1";
const move: WorkbookSessionCommand = {kind: "range.move", sourceSheetId: sheetId, targetSheetId: sheetId,
  sourceRange: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, targetStart: {row: 2, col: 2}};
const write = (row: number, col: number, input: string): WorkbookSessionCommand => ({kind: "cells.write", sheetId, writes: [{row, col, input}]});
async function fixture(stage: "storage" | "serialization") {
  let saved: Uint8Array | null = null, fail = false;
  const error = Error("disk unavailable"), onError = vi.fn(), states: WorkbookPersistenceState[] = [];
  const runtime = {rows: 6, cols: 6, formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
  const backend = {load: async () => saved, save: vi.fn(async (raw: Uint8Array) => {
    if (fail && stage === "storage") throw error;
    saved = raw;
  })};
  const adapter = new RuntimeMsheetFormatAdapter(runtime);
  const owner = await openPersistedWorkbookSession({backend, runtime, onError, onState: state => states.push(state),
    exportDocument: async document => {if (fail && stage === "serialization") throw error; return (await adapter.export(document)).bytes;}});
  const commit = async (command: WorkbookSessionCommand) => {
    const result = await owner.session.execute(command);
    expect(result.status, JSON.stringify(result)).toBe("committed");
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    return result;
  };
  const verifySaved = async (expected: ReturnType<typeof owner.session.snapshot>) => {
    const loaded = await openPersistedWorkbookSession({backend, runtime, onError, onState: () => {}});
    try {expect(loaded.session.snapshot().workbook.document()).toEqual(expected.workbook.document());}
    finally {loaded.dispose(); await loaded.flush();}
  };
  return {owner, commit, verifySaved, error, onError, states, backend, saved: () => saved, fail: (value: boolean) => {fail = value;}};
}

// The host-owned persistence contract keeps a committed command and reports a
// retryable save failure. It intentionally replaces synchronous engine rollback.
it.each(["storage", "serialization"] as const)("retains an atomic move through %s failure and retries without another publication", async stage => {
  const f = await fixture(stage), session = f.owner.session;
  try {
    await f.commit(write(0, 0, "source")); await f.owner.flush();
    const before = session.snapshot(), savedBefore = f.saved(), publications: number[] = [];
    let observed = before.workbook.revision;
    const stop = session.subscribe(snapshot => {if (snapshot.workbook.revision !== observed) {
      observed = snapshot.workbook.revision; publications.push(observed);
    }});
    try {
      f.fail(true); await f.commit(move);
      const after = session.snapshot(); await f.owner.flush();
      expect(f.states.at(-1)).toBe("error"); expect(f.onError).toHaveBeenCalledExactlyOnceWith(f.error);
      expect(f.saved()).toBe(savedBefore); expect(session.snapshot()).toBe(after);
      expect(after.workbook.revision).toBe(before.workbook.revision + 1);
      expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
      expect(publications).toEqual([after.workbook.revision]);
      expect(after.workbook.cell(sheetId, {row: 0, col: 0})).toBeUndefined();
      expect(after.workbook.cell(sheetId, {row: 2, col: 2})?.input).toBe("source");
      expect(before.workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("source");
      f.fail(false); f.owner.retry(); f.owner.retry(); await f.owner.flush();
      expect(f.states.at(-1)).toBe("saved"); expect(session.snapshot()).toBe(after);
      expect(publications).toEqual([after.workbook.revision]); await f.verifySaved(after);
      expect((await session.undo())?.status).toBe("committed"); await f.owner.flush();
      expect(session.snapshot().workbook.document()).toEqual(before.workbook.document()); await f.verifySaved(session.snapshot());
      expect((await session.redo())?.status).toBe("committed"); await f.owner.flush();
      expect(session.snapshot().workbook.document()).toEqual(after.workbook.document()); await f.verifySaved(session.snapshot());
    } finally {stop();}
  } finally {f.owner.dispose(); await f.owner.flush();}
});

it.each(["storage", "serialization"] as const)("preserves volatile results and dependency state through a failed move %s save", async stage => {
  let draws = 0;
  const random = vi.spyOn(Math, "random").mockImplementation(() => (++draws % 100) / 100);
  const f = await fixture(stage), session = f.owner.session;
  try {
    for (const command of [write(0, 0, "source"), write(4, 3, "1"), write(4, 4, "=D5+1"), write(5, 5, "=RAND()")]) await f.commit(command);
    await f.owner.flush();
    const before = session.snapshot(), original = JSON.parse(JSON.stringify(before.workbook.document())), savedBefore = f.saved();
    f.fail(true); await f.commit(move);
    const after = session.snapshot(), moved = JSON.parse(JSON.stringify(after.workbook.document()));
    const randomAfterMove = random.mock.calls.length;
    const volatile = after.workbook.cell(sheetId, {row: 5, col: 5})?.value;
    expect(volatile).toMatchObject({kind: "number"});
    await f.owner.flush();
    expect(f.states.at(-1)).toBe("error"); expect(f.onError).toHaveBeenCalledExactlyOnceWith(f.error);
    expect(f.saved()).toBe(savedBefore); expect(session.snapshot()).toBe(after);
    expect(before.workbook.document()).toEqual(original); expect(after.workbook.document()).toEqual(moved);
    f.fail(false); f.owner.retry(); await f.owner.flush();
    expect(random).toHaveBeenCalledTimes(randomAfterMove);
    expect(session.snapshot()).toBe(after); expect(after.workbook.cell(sheetId, {row: 5, col: 5})?.value).toEqual(volatile);
    await f.verifySaved(after);
    // Undo while saving is broken must supersede the failed moved version.
    f.fail(true); expect((await session.undo())?.status).toBe("committed"); await f.owner.flush();
    const undone = session.snapshot(); expect(undone.workbook.document()).toEqual(original);
    f.fail(false); f.owner.retry(); await f.owner.flush(); expect(session.snapshot()).toBe(undone);
    await f.verifySaved(undone);
    expect((await session.redo())?.status).toBe("committed"); await f.owner.flush();
    expect(session.snapshot().workbook.document()).toEqual(moved);
    await f.commit(write(4, 3, "2")); await f.owner.flush();
    expect(session.snapshot().workbook.cell(sheetId, {row: 4, col: 4})?.value).toEqual({kind: "number", value: 3});
    expect(before.workbook.document()).toEqual(original); expect(after.workbook.document()).toEqual(moved);
    await f.verifySaved(session.snapshot());
  } finally {f.owner.dispose(); await f.owner.flush(); random.mockRestore();}
});

it("saves source clear, target write and rewritten references in one backend write", async () => {
  const f = await fixture("storage"), session = f.owner.session;
  try {
    await f.commit(write(0, 0, "=A1+1")); await f.commit(write(3, 3, "=A1")); await f.owner.flush();
    const before = session.snapshot(); f.backend.save.mockClear();
    await f.commit({...move, targetStart: {row: 0, col: 1}});
    const after = session.snapshot(); await f.owner.flush();
    expect(after.workbook.revision).toBe(before.workbook.revision + 1);
    expect(after.workbook.cell(sheetId, {row: 0, col: 0})).toBeUndefined();
    expect(after.workbook.cell(sheetId, {row: 0, col: 1})?.input).toBe("=B1+1");
    expect(after.workbook.cell(sheetId, {row: 3, col: 3})?.input).toBe("=B1");
    expect(f.backend.save).toHaveBeenCalledTimes(1); expect(f.states.at(-1)).toBe("saved");
    await f.verifySaved(after);
  } finally {f.owner.dispose(); await f.owner.flush();}
});
it("does not save a move rejected by prospective validation", async () => {
  const f = await fixture("storage"), session = f.owner.session;
  try {
    await f.commit(write(0, 0, "blocked"));
    await f.commit({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], allowBlank: true, invalidBehavior: "reject",
      condition: {kind: "list", source: {kind: "literal", values: ["allowed"]}},
    }});
    await f.owner.flush(); const before = session.snapshot(), saved = f.saved(); f.backend.save.mockClear();
    expect(await session.execute({...move, targetStart: {row: 0, col: 1}})).toMatchObject({status: "rejected", code: "dataValidation"});
    await f.owner.flush();
    expect(f.backend.save).not.toHaveBeenCalled(); expect(f.saved()).toBe(saved);
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
    await f.verifySaved(before);
  } finally {f.owner.dispose(); await f.owner.flush();}
});
