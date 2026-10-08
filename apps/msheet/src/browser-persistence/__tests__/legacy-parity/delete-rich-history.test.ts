import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("@msheet/session", () => {throw Error("Use current session entry");});
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {createRichDeleteFixture, expectRichDeleteSuccess} from "../../../../../../packages/session/src/__tests__/helpers/workbook-delete-rich-lane";
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";
it.each(["up", "left"] as const)("publishes and saves the original rich %s deletion once with exact history and clipboard isolation", async shift => {
  const fixture = await createRichDeleteFixture(shift);
  let saved: string;
  try {saved = new TextDecoder().decode((await new RuntimeMsheetFormatAdapter({}).export(fixture.before.workbook.document())).bytes);}
  finally {fixture.s.dispose();}
  const report = vi.fn(), backend = {load: async () => saved, save: vi.fn(async (raw: string) => {saved = raw;})};
  const owner = await openPersistedWorkbookSession({backend, runtime: {}, onError: report, onState: () => {}}), s = owner.session;
  try {
    s.select(fixture.sheetId, {activeCell: fixture.sourceRange.start, ranges: [fixture.sourceRange]});
    expect(s.copySelection()).toMatchObject({status: "copied"});
    s.select(fixture.sheetId, {activeCell: fixture.finalRange.start, ranges: [fixture.finalRange]});
    await owner.flush(); backend.save.mockClear();
    const before = s.snapshot(), captured = s.exportClipboardDocuments();
    expect(before.workbook.document()).toEqual(fixture.before.workbook.document());
    expect(before.history).toMatchObject({undoDepth: 0, redoDepth: 0}); expect(before.clipboardOverlayVisible).toBe(true);
    let observed = before.workbook;
    const revisions: number[] = [], stop = s.subscribe(snapshot => {if (snapshot.workbook !== observed) {observed = snapshot.workbook; revisions.push(observed.revision);}});
    const assertReopen = async () => {
      const reopened = await openPersistedWorkbookSession({backend, runtime: {}, onError: report, onState: () => {}});
      try {expect(reopened.session.snapshot().workbook.document()).toEqual(s.snapshot().workbook.document());}
      finally {reopened.dispose(); await reopened.flush();}
    };
    const assertClipboard = () => {expect(s.exportClipboardDocuments()).toEqual(captured); expect(s.snapshot().clipboard).toBe(before.clipboard);};
    try {
      expect(await s.execute({kind: "session.shiftSelectionCells", axis: shift === "up" ? "row" : "column", operation: "delete"})).toMatchObject({status: "committed"});
      await owner.flush(); const after = s.snapshot();
      expectRichDeleteSuccess(fixture, s);
      expect(revisions).toEqual([before.workbook.revision + 1]); expect(backend.save).toHaveBeenCalledOnce();
      expect(after.selection).toEqual(before.selection); expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
      assertClipboard(); expect(after.clipboardOverlayVisible).toBe(false); await assertReopen();
      await s.undo(); await owner.flush();
      expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().history).toMatchObject({undoDepth: 0, redoDepth: 1});
      expect(backend.save).toHaveBeenCalledTimes(2); assertClipboard(); await assertReopen();
      await s.redo(); await owner.flush();
      expect(s.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(s.snapshot().history).toMatchObject({undoDepth: 1, redoDepth: 0});
      expectRichDeleteSuccess(fixture, s); assertClipboard(); await assertReopen();
      expect(revisions).toEqual([1, 2, 3].map(offset => before.workbook.revision + offset));
      expect(backend.save).toHaveBeenCalledTimes(3); expect(report).not.toHaveBeenCalled();
    } finally {stop();}
  } finally {owner.dispose(); await owner.flush();}
});
