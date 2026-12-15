import {expect, it, vi} from "vitest";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import type {WorkbookSessionCommand} from "@msheet/session/runtime";
import {openPersistedWorkbookSession, type WorkbookPersistenceState} from "../../workbook-session-persistence";

it.each(["storage", "serialization"] as const)("retains a table deletion after %s failure and saves the current history version on retry", async stage => {
  let saved: Uint8Array | null = null, fail = false;
  const error = Error("persist failed"), onError = vi.fn(), states: WorkbookPersistenceState[] = [];
  const backend = {load: async () => saved, save: vi.fn(async (raw: Uint8Array) => {
    if (fail && stage === "storage") throw error;
    saved = raw;
  })};
  const adapter = new RuntimeMsheetFormatAdapter({});
  const owner = await openPersistedWorkbookSession({backend, runtime: {rows: 8, cols: 8}, onError,
    onState: state => states.push(state), exportDocument: async document => {
      if (fail && stage === "serialization") throw error;
      return (await adapter.export(document)).bytes;
    }});
  const session = owner.session, sheetId = "sheet-1", auditSheetId = "sheet-2";
  const commit = async (command: WorkbookSessionCommand) => {
    const result = await session.execute(command);
    expect(result.status, JSON.stringify(result)).toBe("committed");
  };
  const verifySaved = async (expected: ReturnType<typeof session.snapshot>) => {
    const reopened = await openPersistedWorkbookSession({backend, runtime: {}, onError, onState: () => {}});
    try {expect(reopened.session.snapshot().workbook.document()).toEqual(expected.workbook.document());}
    finally {reopened.dispose(); await reopened.flush();}
  };
  try {
    await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "Removed"}, {row: 2, col: 1, input: "1"}]});
    await commit({kind: "table.create", sheetId, name: "T", start: {row: 1, col: 1}, end: {row: 2, col: 1}});
    await commit({kind: "sheet.create", name: "Sheet2"});
    await commit({kind: "cells.write", sheetId: auditSheetId, writes: [{row: 0, col: 0, input: "=T[Removed]"}]});
    await owner.flush();
    const before = session.snapshot(), original = JSON.parse(JSON.stringify(before.workbook.document())), savedBefore = saved;
    expect(before.workbook.cell(auditSheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 1});
    let revision = before.workbook.revision;
    const publications: number[] = [];
    const unsubscribe = session.subscribe(snapshot => {
      if (snapshot.workbook.revision !== revision) {revision = snapshot.workbook.revision; publications.push(revision);}
    });
    try {
      fail = true;
      await commit({kind: "range.shiftCells", sheetId, operation: "delete", axis: "row", range: {
        start: {row: 1, col: 1}, end: {row: 2, col: 1},
      }});
      const after = session.snapshot(), deleted = JSON.parse(JSON.stringify(after.workbook.document()));
      await owner.flush();
      expect(states.at(-1)).toBe("error");
      expect(onError).toHaveBeenCalledExactlyOnceWith(error);
      expect(saved).toBe(savedBefore);
      expect(session.snapshot()).toBe(after);
      expect(after.workbook.revision).toBe(before.workbook.revision + 1);
      expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
      expect(publications).toEqual([after.workbook.revision]);
      expect(after.workbook.tables).toEqual({});
      expect(after.workbook.cell(sheetId, {row: 1, col: 1})).toBeUndefined();
      expect(after.workbook.cell(sheetId, {row: 2, col: 1})).toBeUndefined();
      expect(after.workbook.cellEditorInput(auditSheetId, {row: 0, col: 0})).toBe("=#REF!");
      expect(before.workbook.document()).toEqual(original);
      expect(after.workbook.document()).toEqual(deleted);
      // The host retries committed versions; saving does not replay a command.
      fail = false; owner.retry(); owner.retry(); await owner.flush();
      expect(states.at(-1)).toBe("saved");
      expect(session.snapshot()).toBe(after);
      expect(publications).toEqual([after.workbook.revision]);
      await verifySaved(after);
      // An undo during another outage supersedes the previously saved deletion.
      fail = true;
      expect((await session.undo())?.status).toBe("committed");
      await owner.flush();
      const undone = session.snapshot();
      expect(states.at(-1)).toBe("error");
      expect(undone.workbook.document()).toEqual(original);
      expect(after.workbook.document()).toEqual(deleted);
      expect(before.workbook.document()).toEqual(original);
      fail = false; owner.retry(); await owner.flush();
      expect(session.snapshot()).toBe(undone);
      expect(publications).toEqual([after.workbook.revision, undone.workbook.revision]);
      await verifySaved(undone);
      expect((await session.redo())?.status).toBe("committed");
      await owner.flush();
      expect(session.snapshot().workbook.document()).toEqual(deleted);
      await verifySaved(session.snapshot());
      expect(before.workbook.document()).toEqual(original);
      expect(after.workbook.document()).toEqual(deleted);
    } finally {unsubscribe();}
  } finally {owner.dispose(); await owner.flush();}
});
