import {expect, it, vi} from "vitest";
import {getWorkbookTrimWhitespaceReadModel} from "@msheet/session/runtime";
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";
const sheetId = "sheet-1";
it("saves the original trimmed literal once and reopens its text kind through the native adapter", async () => {
  let saved: Uint8Array | null = null;
  const backend = {load: async () => saved, save: vi.fn(async (raw: Uint8Array) => {saved = raw;})}, onError = vi.fn();
  const open = () => openPersistedWorkbookSession({backend, runtime: {rows: 20, cols: 10}, onError, onState: () => {}});
  const owner = await open(), session = owner.session;
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "  persisted   text  "}]})).status).toBe("committed");
    await owner.flush(); await session.clearHistory(); backend.save.mockClear();
    const before = session.snapshot(), notify = vi.fn(), stop = session.subscribe(notify);
    const model = getWorkbookTrimWhitespaceReadModel(before); expect(model.selectedCellCount).toBe(1);
    expect((await session.execute(model.command!)).status).toBe("committed"); stop(); await owner.flush();
    const after = session.snapshot(); expect(notify).toHaveBeenCalledOnce(); expect(after.history.undoDepth).toBe(1);
    expect(backend.save).toHaveBeenCalledOnce(); expect(onError).not.toHaveBeenCalled();
    const reopened = await open();
    try {
      expect(reopened.session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})).toMatchObject({input: "persisted text", value: "persisted text", source: {kind: "text"}});
      expect(reopened.session.snapshot().workbook.document()).toEqual(after.workbook.document());
    } finally {reopened.dispose(); await reopened.flush();}
    await session.undo(); await owner.flush();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    const undone = await open();
    try {expect(undone.session.snapshot().workbook.document()).toEqual(before.workbook.document());}
    finally {undone.dispose(); await undone.flush();}
    await session.redo(); await owner.flush(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    const redone = await open();
    try {expect(redone.session.snapshot().workbook.document()).toEqual(after.workbook.document());}
    finally {redone.dispose(); await redone.flush();}
    expect(onError).not.toHaveBeenCalled();
  } finally {owner.dispose(); await owner.flush();}
});
