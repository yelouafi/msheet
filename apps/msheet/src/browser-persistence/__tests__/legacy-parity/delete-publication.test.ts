import {expect, it, vi} from "vitest";
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";

it.each(["row", "column"] as const)("deletes one cell along %s with one publication and host save", async axis => {
  let saved: Uint8Array | null = null;
  const backend = {load: async () => saved, save: vi.fn(async (raw: Uint8Array) => {saved = raw;})};
  const onError = vi.fn(), owner = await openPersistedWorkbookSession({backend, runtime: {rows: 8, cols: 8}, onError, onState: () => {}});
  const session = owner.session, sheetId = "sheet-1", removed = {row: 1, col: 1};
  const survivor = axis === "row" ? {row: 2, col: 1} : {row: 1, col: 2};
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      {...removed, input: "remove"}, {...survivor, input: "survive"},
    ]})).status).toBe("committed");
    await owner.flush();
    const before = session.snapshot(), original = before.workbook.document(), saves = backend.save.mock.calls.length;
    const listener = vi.fn(), unsubscribe = session.subscribe(listener);
    try {
      expect((await session.execute({kind: "range.shiftCells", sheetId, axis, operation: "delete", range: {start: removed, end: removed}})).status).toBe("committed");
      await owner.flush();
      const after = session.snapshot(), deleted = after.workbook.document();
      expect(after.workbook.cellEditorInput(sheetId, removed)).toBe("survive");
      expect(after.workbook.cell(sheetId, survivor)).toBeUndefined();
      expect(after.workbook.revision).toBe(before.workbook.revision + 1);
      expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
      expect(listener).toHaveBeenCalledExactlyOnceWith(after);
      expect(backend.save).toHaveBeenCalledTimes(saves + 1);
      const reopened = await openPersistedWorkbookSession({backend, runtime: {}, onError, onState: () => {}});
      try {expect(reopened.session.snapshot().workbook.document()).toEqual(deleted);}
      finally {reopened.dispose(); await reopened.flush();}
      expect((await session.undo())?.status).toBe("committed");
      expect(session.snapshot().workbook.document()).toEqual(original);
      expect((await session.redo())?.status).toBe("committed");
      expect(session.snapshot().workbook.document()).toEqual(deleted);
      expect(before.workbook.document()).toEqual(original);
      expect(after.workbook.document()).toEqual(deleted);
      await owner.flush(); expect(onError).not.toHaveBeenCalled();
    } finally {unsubscribe();}
  } finally {owner.dispose(); await owner.flush();}
});
