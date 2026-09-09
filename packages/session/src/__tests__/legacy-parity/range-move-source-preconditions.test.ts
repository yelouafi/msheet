import {expect, it, vi} from "vitest";
import {createWorkbookSession} from "../../workbook-session";
const sheetId = "sheet-1";
it("keeps cut authority in its originating session when content crosses a workbook boundary", async () => {
  const source = createWorkbookSession({rows: 6, cols: 6}, () => {}), target = createWorkbookSession({rows: 6, cols: 6}, () => {});
  try {
    expect((await source.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "source"}]})).status).toBe("committed");
    expect(source.cutSelection().status).toBe("cut");
    const before = source.snapshot(), notify = vi.fn(), stop = source.subscribe(notify);
    try {
      target.selectCell(sheetId, {row: 2, col: 2});
      const documents = JSON.parse(JSON.stringify(source.exportClipboardDocuments()));
      expect((await target.pasteClipboardDocuments(documents)).status).toBe("committed");
      expect(target.snapshot().workbook.cell(sheetId, {row: 2, col: 2})?.input).toBe("source");
      expect(source.snapshot()).toBe(before); expect(notify).not.toHaveBeenCalled();
      expect(source.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("source");
      expect(source.snapshot().clipboard?.mode).toBe("cut");
      expect(target.snapshot().clipboard).toBeNull();
      expect((await target.pasteClipboard()).status).toBe("rejected");
      expect(source.snapshot()).toBe(before);
      expect((await target.undo())?.status).toBe("committed");
      expect(source.snapshot()).toBe(before);
      expect(target.snapshot().workbook.cell(sheetId, {row: 2, col: 2})).toBeUndefined();
    } finally {stop();}
  } finally {source.dispose(); target.dispose();}
});
it("rejects stale cut revisions after completed and queued source edits without a move publication", async () => {
  for (const queued of [false, true]) {
    const session = createWorkbookSession({rows: 6, cols: 6}, () => {});
    try {
      expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "source"}]})).status).toBe("committed");
      expect(session.cutSelection().status).toBe("cut");
      session.selectCell(sheetId, {row: 2, col: 2});
      const edit = session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "updated"}]});
      if (!queued) await edit;
      const before = session.snapshot(), revisions: number[] = [];
      let observed = before.workbook.revision;
      const stop = session.subscribe(snapshot => {if (snapshot.workbook.revision !== observed) {observed = snapshot.workbook.revision; revisions.push(observed);}});
      try {
        const paste = session.pasteClipboard();
        expect((await edit).status).toBe("committed");
        const afterEdit = session.snapshot();
        expect(await paste).toMatchObject({status: "rejected", code: "staleCutSource"});
        expect(session.snapshot().workbook).toBe(afterEdit.workbook);
        expect(session.snapshot().history).toEqual(afterEdit.history);
        expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("updated");
        expect(session.snapshot().workbook.cell(sheetId, {row: 2, col: 2})).toBeUndefined();
        expect(revisions).toEqual(queued ? [before.workbook.revision + 1] : []);
      } finally {stop();}
    } finally {session.dispose();}
  }
});
