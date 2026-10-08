import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("@msheet/session", () => {throw Error("Use current session entry");});
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {createRichDeleteFixture, expectRichDeleteSuccess} from "../../../../../../packages/session/src/__tests__/helpers/workbook-delete-rich-lane";
import {openPersistedWorkbookSession, type WorkbookPersistenceState} from "../../workbook-session-persistence";

// Host saves are asynchronous. Failure retains the published edit and retries
// its immutable document instead of rolling back a user's completed command.
it.each((["up", "left"] as const).flatMap(shift => (["storage", "serialization"] as const).map(stage => ({shift, stage}))))("recovers original rich $shift deletion after $stage failure", async ({shift, stage}) => {
  const fixture = await createRichDeleteFixture(shift), adapter = new RuntimeMsheetFormatAdapter({});
  let saved: string;
  try {saved = new TextDecoder().decode((await adapter.export(fixture.before.workbook.document())).bytes);}
  finally {fixture.s.dispose();}
  let fail = false;
  const error = Error("delete cells persistence failure"), report = vi.fn(), states: WorkbookPersistenceState[] = [];
  const backend = {load: async () => saved, save: vi.fn(async (raw: string) => {if (fail && stage === "storage") throw error; saved = raw;})};
  const owner = await openPersistedWorkbookSession({backend, runtime: {}, onError: report, onState: state => states.push(state),
    exportDocument: async document => {if (fail && stage === "serialization") throw error; return (await adapter.export(document)).bytes;}}), s = owner.session;
  try {
    s.select(fixture.sheetId, {activeCell: fixture.sourceRange.start, ranges: [fixture.sourceRange]}); s.copySelection();
    s.select(fixture.sheetId, {activeCell: fixture.finalRange.start, ranges: [fixture.finalRange]}); await owner.flush(); backend.save.mockClear();
    const before = s.snapshot(), savedBefore = saved, captured = s.exportClipboardDocuments();
    let observed = before.workbook; const revisions: number[] = [];
    const stop = s.subscribe(snapshot => {if (snapshot.workbook !== observed) {observed = snapshot.workbook; revisions.push(observed.revision);}});
    try {
      fail = true;
      expect(await s.execute({kind: "session.shiftSelectionCells", axis: shift === "up" ? "row" : "column", operation: "delete"})).toMatchObject({status: "committed"});
      const after = s.snapshot(); await owner.flush();
      expectRichDeleteSuccess(fixture, s);
      expect(revisions).toEqual([before.workbook.revision + 1]); expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
      expect(after.selection).toEqual(before.selection); expect(after.clipboard).toBe(before.clipboard); expect(after.clipboardOverlayVisible).toBe(false);
      expect(s.exportClipboardDocuments()).toEqual(captured); expect(s.snapshot()).toBe(after);
      expect(saved).toBe(savedBefore); expect(states.at(-1)).toBe("error"); expect(report).toHaveBeenCalledExactlyOnceWith(error);
      expect(backend.save).toHaveBeenCalledTimes(stage === "storage" ? 1 : 0);
      fail = false; backend.save.mockClear(); owner.retry(); owner.retry(); await owner.flush();
      expect(states.at(-1)).toBe("saved"); expect(backend.save).toHaveBeenCalledOnce(); expect(s.snapshot()).toBe(after);
      expect(revisions).toEqual([before.workbook.revision + 1]); expect(s.exportClipboardDocuments()).toEqual(captured);
      const reopened = await openPersistedWorkbookSession({backend, runtime: {}, onError: report, onState: () => {}});
      try {expect(reopened.session.snapshot().workbook.document()).toEqual(after.workbook.document()); expectRichDeleteSuccess(fixture, reopened.session);}
      finally {reopened.dispose(); await reopened.flush();}
      await s.undo(); await owner.flush(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
      await s.redo(); await owner.flush(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
      expectRichDeleteSuccess(fixture, s); expect(s.exportClipboardDocuments()).toEqual(captured);
      expect(revisions).toEqual([1, 2, 3].map(offset => before.workbook.revision + offset)); expect(backend.save).toHaveBeenCalledTimes(3);
      expect(report).toHaveBeenCalledOnce();
    } finally {stop();}
  } finally {fail = false; owner.dispose(); await owner.flush();}
});
