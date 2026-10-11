import {expect, it, vi} from "vitest";
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";
const id = "sheet-1", origin = {row: 0, col: 0}, target = {row: 4, col: 4};
it("publishes and persists exactly once", async () => {await placement(false);});
it("rolls a rejecting DV write back without publishing or persisting", async () => {await placement(true);});
async function placement(reject: boolean) {
  let saved: Uint8Array | null = null;
  const onError = vi.fn(), backend = {load: async () => saved, save: vi.fn(async (raw: Uint8Array) => {saved = raw;})};
  const owner = await openPersistedWorkbookSession({backend, runtime: {rows: 8, cols: 8}, onError, onState: () => {}}), session = owner.session;
  try {
    expect((await session.execute({kind: "cells.write", sheetId: id, writes: [{...origin, input: reject ? "Invalid" : "source"}]})).status).toBe("committed");
    if (reject) expect((await session.execute({kind: "dataValidation.create", sheetId: id, definition: {
      ranges: [{start: origin, end: origin}], condition: {kind: "list", source: {kind: "literal", values: ["Allowed"]}}, invalidBehavior: "reject", allowBlank: false,
    }})).status).toBe("committed");
    await owner.flush(); backend.save.mockClear();
    const before = session.snapshot(), savedBefore = saved, source = before.workbook.captureRange(id, {start: origin, end: origin});
    let observed = before.workbook.revision;
    const publications: number[] = [], stop = session.subscribe(snapshot => {
      if (snapshot.workbook.revision !== observed) {observed = snapshot.workbook.revision; publications.push(observed);}
    });
    const outcome = await session.execute({kind: "range.paste", source, targetSheetId: id, targetStart: target, targetPlacement: {kind: "insertCells", shift: "down"}});
    await owner.flush(); stop();
    if (reject) {
      expect(outcome).toMatchObject({status: "rejected", code: "dataValidation"});
      expect(publications).toEqual([]); expect(backend.save).not.toHaveBeenCalled(); expect(saved).toBe(savedBefore);
      expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
      expect(session.snapshot().history).toEqual(before.history);
    } else {
      expect(outcome.status).toBe("committed"); expect(publications).toEqual([before.workbook.revision + 1]); expect(backend.save).toHaveBeenCalledTimes(1);
      const after = session.snapshot();
      expect(after.workbook.cell(id, target)?.input).toBe("source"); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
      const reloaded = await openPersistedWorkbookSession({backend, runtime: {}, onError, onState: () => {}});
      try {expect(reloaded.session.snapshot().workbook.document()).toEqual(after.workbook.document());}
      finally {reloaded.dispose(); await reloaded.flush();}
      await session.undo(); await owner.flush(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
      await session.redo(); await owner.flush(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    }
    expect(onError).not.toHaveBeenCalled();
  } finally {owner.dispose(); await owner.flush();}
}
